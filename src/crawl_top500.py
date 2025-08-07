# -*- coding: utf-8 -*-
"""
네이버 데이터랩 쇼핑인사이트 - 인기 키워드 TOP500 자동수집 (월간/직접입력: 시작~종료 연월)
- 분류(1/2/3) 선택 → 기간 '월간' + '직접입력' → 시작·종료 연월 지정 → 조회 → 25페이지 순회 → CSV/XLSX 저장
- Anaconda + selenium + webdriver-manager + pandas + openpyxl 기준

사용 예)
  python src/crawl_top500.py --cat1 "패션의류" --cat2 "여성의류" --cat3 "티셔츠" --start_ym 2024-07 --end_ym 2025-06
  python src/crawl_top500.py --cat1 "디지털/가전" --cat2 "컴퓨터" --cat3 "노트북" --start_ym 2024-01 --end_ym 2024-12 --headless --out_fmt csv
"""

import os, sys, time, csv, re, argparse
from datetime import datetime
from typing import List, Optional, Tuple

import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import (
    TimeoutException, NoSuchElementException, ElementClickInterceptedException
)
from webdriver_manager.chrome import ChromeDriverManager

URL = "https://datalab.naver.com/shoppingInsight/sCategory.naver"

# ---------------------- 유틸 ----------------------
def ts() -> str:
    return datetime.now().strftime("%Y%m%d_%H%M%S")

def ensure_dir(p: str):
    os.makedirs(p, exist_ok=True)

def log(msg: str):
    print(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}", flush=True)

def create_driver(headless: bool=False) -> webdriver.Chrome:
    opts = webdriver.ChromeOptions()
    if headless:
        opts.add_argument("--headless=new")
    opts.add_argument("--window-size=1400,2200")
    opts.add_argument("--disable-gpu")
    opts.add_argument("--no-sandbox")
    # 필요 시 로그인 프로필 재사용:
    # opts.add_argument(r"--user-data-dir=/path/to/your/chrome-profile")
    driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=opts)
    return driver

def wait_ready(driver: webdriver.Chrome, timeout=20):
    WebDriverWait(driver, timeout).until(
        EC.presence_of_element_located((By.CSS_SELECTOR, "#content"))
    )

def parse_ym(ym_str: str) -> Tuple[str, str]:
    # 'YYYY-MM' -> (YYYY, MM with zero padding)
    dt = datetime.strptime(ym_str, "%Y-%m")
    return dt.strftime("%Y"), dt.strftime("%m")

# ---------------------- 드롭다운/폼 조작 ----------------------
def _open_select_dropdown(select_el):
    btn = select_el.find_element(By.CSS_SELECTOR, ".select_btn")
    drv = btn._parent
    drv.execute_script("arguments[0].scrollIntoView({block:'center'});", btn)
    time.sleep(0.05)
    _safe_click(btn)          # ← 보강된 안전 클릭
    time.sleep(0.15)

def _pick_option_in_select(select_el, option_text: Optional[str]=None, data_cid: Optional[str]=None) -> Optional[str]:
    ul = select_el.find_element(By.CSS_SELECTOR, "ul.select_list")
    options = ul.find_elements(By.CSS_SELECTOR, "a.option")
    target = None
    if data_cid:
        for a in options:
            if a.get_attribute("data-cid") == data_cid:
                target = a; break
    elif option_text:
        for a in options:
            if (a.text or "").strip() == option_text.strip():
                target = a; break
    if target is None:
        return None
    try:
        target.click()
    except ElementClickInterceptedException:
        target._parent.execute_script("arguments[0].click();", target)
    time.sleep(0.2)
    try:
        label = select_el.find_element(By.CSS_SELECTOR, ".select_btn").text.strip()
    except Exception:
        label = option_text or data_cid or ""
    return label

def _safe_click(el, timeout_parent=None):
    drv = el._parent
    try:
        # 보이는지/클릭 가능한지 대기(가능하면)
        if timeout_parent:
            WebDriverWait(timeout_parent, 5).until(EC.element_to_be_clickable(el))
    except Exception:
        pass
    try:
        el.click()
    except Exception:
        drv.execute_script("arguments[0].click();", el)

def _close_any_open_dropdowns(driver):
    # 폼 영역의 빈 곳을 클릭해 열려있는 select_list를 닫음
    try:
        scope = driver.find_element(By.CSS_SELECTOR, ".section.insite_inquiry .insite_form")
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", scope)
        driver.execute_script("arguments[0].click();", scope)
    except Exception:
        # 최후: body 클릭
        driver.execute_script("document.body.click();")

def _select_option_scrollable(select_el, target_text: str, timeout=8, max_scroll=20) -> bool:
    """
    커스텀 드롭다운(ul.select_list)에서 스크롤을 반복하며 target_text를 가진 a.option을 찾아 클릭.
    target_text는 '07'/'7' 모두 허용(lstrip('0') 비교).
    """
    # 드롭다운 열기
    _open_select_dropdown(select_el)

    # 옵션 컨테이너/초기 옵션 로드 대기
    ul = WebDriverWait(select_el, timeout).until(
        EC.presence_of_element_located((By.CSS_SELECTOR, "ul.select_list"))
    )

    drv = select_el._parent
    def _match(opt_text: str) -> bool:
        return opt_text.strip() == target_text.strip() or \
               opt_text.strip().lstrip("0") == target_text.strip().lstrip("0")

    # 스크롤 탐색 루프
    last_seen_count = -1
    for _ in range(max_scroll):
        # 현재 보이는 옵션들에서 먼저 검색
        options = ul.find_elements(By.CSS_SELECTOR, "a.option")
        for a in options:
            if _match(a.text):
                try:
                    a.click()
                except Exception:
                    drv.execute_script("arguments[0].click();", a)
                time.sleep(0.15)
                return True

        # 더 이상 새 옵션이 안 뜨면 종료
        if len(options) == last_seen_count:
            break
        last_seen_count = len(options)

        # 아래로 스크롤
        drv.execute_script("arguments[0].scrollTop = arguments[0].scrollTop + arguments[0].offsetHeight;", ul)
        time.sleep(0.12)

    return False

def _dump_select_btns(driver, tag="DEBUG"):
    try:
        btns = driver.find_elements(By.CSS_SELECTOR, ".set_period_target .select .select_btn")
        texts = [b.text.strip() for b in btns]
        log(f"{tag} 현재 연월 버튼 표시: {texts}")
    except Exception:
        pass

def _dump_select_btns(tag, driver):
    btns = driver.find_elements(By.CSS_SELECTOR, ".set_period_target .select .select_btn")
    log(f"{tag} 현재 연월 버튼 표시: {[b.text.strip() for b in btns]}")

def _get_period_groups(driver, timeout=10):
    """
    returns (start_group_el, end_group_el)
    각 group 안에서 .select.w2(연), .select.w3(월)을 찾는다.
    """
    form_scope = _get_inquiry_form_scope(driver, timeout)
    groups = form_scope.find_elements(By.CSS_SELECTOR, ".set_period_target > span")
    # 보통 2개(span, bar, span)인데 bar를 사이에 두고 '시작 span'과 '종료 span'이 있습니다.
    # bar(<span class='bar'>)를 제외하고 실제 select를 가진 span만 뽑는다.
    real_groups = [g for g in groups if g.find_elements(By.CSS_SELECTOR, ".select")]
    if len(real_groups) < 2:
        raise RuntimeError("기간 입력 그룹(span)이 2개 미만입니다. UI 구조를 확인하세요.")
    return real_groups[0], real_groups[-1]  # (start, end)

def _find_year_month_selects(group_el):
    year_sel = group_el.find_element(By.CSS_SELECTOR, ".select.w2")
    month_sel = group_el.find_element(By.CSS_SELECTOR, ".select.w3")
    return year_sel, month_sel

def _opt_text(a):
    # 옵션 텍스트 판독 보강: .text → textContent → innerText 순으로
    t = (a.text or "").strip()
    if not t:
        t = (a.get_attribute("textContent") or "").strip()
    if not t:
        t = (a.get_attribute("innerText") or "").strip()
    return t

def _eq_text(opt_str, target):
    return opt_str == target or opt_str.lstrip("0") == target.lstrip("0")

def _select_option_scrollable(select_el, target_text: str, timeout=8, max_scroll=24) -> bool:
    _open_select_dropdown(select_el)
    ul = WebDriverWait(select_el, timeout).until(
        EC.presence_of_element_located((By.CSS_SELECTOR, "ul.select_list"))
    )
    drv = select_el._parent
    last_seen_count = -1
    for _ in range(max_scroll):
        options = ul.find_elements(By.CSS_SELECTOR, "a.option")
        for a in options:
            txt = _opt_text(a)
            if txt and _eq_text(txt, target_text):
                try:
                    a.click()
                except Exception:
                    drv.execute_script("arguments[0].click();", a)
                time.sleep(0.15)
                return True
        # 더 이상 새 항목이 안 늘어나면 중단
        if len(options) == last_seen_count:
            break
        last_seen_count = len(options)
        # 아래로 스크롤
        drv.execute_script(
            "arguments[0].scrollTop = arguments[0].scrollTop + arguments[0].offsetHeight;", ul
        )
        time.sleep(0.12)
    return False

def select_option_exact(select_el, option_text: str) -> bool:
    # 표시 텍스트로 정확 매칭 선택
    _open_select_dropdown(select_el)
    ul = select_el.find_element(By.CSS_SELECTOR, "ul.select_list")
    opts = ul.find_elements(By.CSS_SELECTOR, "a.option")
    for o in opts:
        # 월/일이 '07' 같이 0채움일 가능성 고려: 양쪽 lstrip('0') 비교 보조
        if o.text.strip() == option_text.strip() or o.text.strip().lstrip("0") == option_text.strip().lstrip("0"):
            try:
                o.click()
            except ElementClickInterceptedException:
                o._parent.execute_script("arguments[0].click();", o)
            time.sleep(0.15)
            return True
    return False

def _get_inquiry_form_scope(driver, timeout=15):
    return WebDriverWait(driver, timeout).until(
        EC.presence_of_element_located((By.CSS_SELECTOR, ".section.insite_inquiry .insite_form"))
    )

def set_category(driver: webdriver.Chrome, cat1: Optional[str], cat2: Optional[str], cat3: Optional[str], timeout=20):
    log("카테고리 선택 시작")
    form_scope = _get_inquiry_form_scope(driver, timeout)
    category_block = form_scope.find_element(By.CSS_SELECTOR, ".form_row .set_period.category")

    def _selects():
        # 매번 DOM을 다시 읽어서 ‘동적 등장’을 반영
        return category_block.find_elements(By.CSS_SELECTOR, ".select")

    # 1) 1분류
    if cat1:
        # 1분류 드롭다운은 항상 존재하므로 첫 번째 .select
        sel1 = _selects()[0]
        _open_select_dropdown(sel1)
        # 옵션 목록 로드 대기
        WebDriverWait(sel1, timeout).until(
            lambda el: len(el.find_elements(By.CSS_SELECTOR, "ul.select_list a.option")) > 0
        )
        chosen = _pick_option_in_select(sel1, option_text=cat1)
        if not chosen:
            opts = [o.text.strip() for o in sel1.find_elements(By.CSS_SELECTOR, "ul.select_list a.option")]
            log(f"DEBUG: 1분류 옵션 목록 = {opts}")
            raise RuntimeError(f"1분류 '{cat1}' 옵션을 찾지 못했습니다.")
        log(f"1분류 선택: {chosen}")

    # 2) 2분류 (1분류 선택 후 ‘등장’ 대기)
    if cat2:
        # 2분류 .select가 DOM에 생길 때까지 대기
        WebDriverWait(category_block, timeout).until(lambda _: len(_selects()) >= 2)
        sel2 = _selects()[1]
        _open_select_dropdown(sel2)
        # 옵션 목록 로드 대기
        WebDriverWait(sel2, timeout).until(
            lambda el: len(el.find_elements(By.CSS_SELECTOR, "ul.select_list a.option")) > 0
        )
        chosen = _pick_option_in_select(sel2, option_text=cat2)
        if not chosen:
            opts = [o.text.strip() for o in sel2.find_elements(By.CSS_SELECTOR, "ul.select_list a.option")]
            log(f"DEBUG: 2분류 옵션 목록 = {opts}")
            raise RuntimeError(f"2분류 '{cat2}' 옵션을 찾지 못했습니다.")
        log(f"2분류 선택: {chosen}")

    # 3) 3분류 (2분류 선택 후 ‘등장’ 대기)
    if cat3:
        # 일부 카테고리는 3분류가 없을 수 있으므로 존재 유무부터 확인
        try:
            WebDriverWait(category_block, timeout).until(lambda _: len(_selects()) >= 3)
        except TimeoutException:
            raise RuntimeError("3분류 드롭다운이 보이지 않습니다. 해당 카테고리는 3분류가 없을 수 있습니다.")
        sel3 = _selects()[2]
        _open_select_dropdown(sel3)
        WebDriverWait(sel3, timeout).until(
            lambda el: len(el.find_elements(By.CSS_SELECTOR, "ul.select_list a.option")) > 0
        )
        chosen = _pick_option_in_select(sel3, option_text=cat3)
        if not chosen:
            opts = [o.text.strip() for o in sel3.find_elements(By.CSS_SELECTOR, "ul.select_list a.option")]
            log(f"DEBUG: 3분류 옵션 목록 = {opts}")
            raise RuntimeError(f"3분류 '{cat3}' 옵션을 찾지 못했습니다.")
        log(f"3분류 선택: {chosen}")

def set_period_monthly_custom_range(driver: webdriver.Chrome, start_ym: str, end_ym: str, timeout=15):
    y1, m1 = parse_ym(start_ym)
    y2, m2 = parse_ym(end_ym)

    log(f"기간 설정 시작: 월간 / 직접입력 / {start_ym} ~ {end_ym}")
    form_scope = _get_inquiry_form_scope(driver, timeout)

    # 단위: 월간
    unit_dropdown = form_scope.find_element(By.CSS_SELECTOR, ".select.w4")
    _open_select_dropdown(unit_dropdown)
    WebDriverWait(unit_dropdown, timeout).until(
        lambda el: len(el.find_elements(By.CSS_SELECTOR, "ul.select_list a.option")) > 0
    )
    ok = False
    for o in unit_dropdown.find_elements(By.CSS_SELECTOR, "ul.select_list a.option"):
        if _eq_text(_opt_text(o), "월간"):
            _safe_click(o); ok = True; break
    if not ok: raise RuntimeError("기간 단위 '월간' 옵션을 찾지 못했습니다.")
    time.sleep(0.2); _close_any_open_dropdowns(driver)

    # 범위: 직접입력
    labels = form_scope.find_elements(By.CSS_SELECTOR, "label.period")
    picked = False
    for lbl in labels:
        if _eq_text(lbl.text.strip(), "직접입력"):
            driver.execute_script("arguments[0].scrollIntoView({block:'center'});", lbl)
            time.sleep(0.05); _safe_click(lbl); picked = True; break
    if not picked: raise RuntimeError("기간 범위 '직접입력' 라벨을 찾지 못했습니다.")
    time.sleep(0.25)

    # 시작/종료 그룹 분리
    start_group, end_group = _get_period_groups(driver, timeout)
    sy_sel, sm_sel = _find_year_month_selects(start_group)
    ey_sel, em_sel = _find_year_month_selects(end_group)

    # 시작 연/월
    if not _select_option_scrollable(sy_sel, y1, timeout=timeout):
        opts = [_opt_text(o) for o in sy_sel.find_elements(By.CSS_SELECTOR, "ul.select_list a.option")]
        log(f"DEBUG 시작연 옵션(가시): {opts}"); raise RuntimeError(f"시작 연 '{y1}' 옵션을 못 찾았습니다.")
    time.sleep(0.15); _close_any_open_dropdowns(driver)

    if not _select_option_scrollable(sm_sel, m1, timeout=timeout):
        opts = [_opt_text(o) for o in sm_sel.find_elements(By.CSS_SELECTOR, "ul.select_list a.option")]
        log(f"DEBUG 시작월 옵션(가시): {opts}"); raise RuntimeError(f"시작 월 '{m1}' 옵션을 못 찾았습니다.")
    time.sleep(0.15); _close_any_open_dropdowns(driver)

    # 종료 연/월 (문제 지점)
    if not _select_option_scrollable(ey_sel, y2, timeout=timeout):
        opts = [_opt_text(o) for o in ey_sel.find_elements(By.CSS_SELECTOR, "ul.select_list a.option")]
        log(f"DEBUG 종료연 옵션(가시): {opts}"); raise RuntimeError(f"종료 연 '{y2}' 옵션을 못 찾았습니다.")
    time.sleep(0.15); _close_any_open_dropdowns(driver)

    if not _select_option_scrollable(em_sel, m2, timeout=timeout):
        opts = [_opt_text(o) for o in em_sel.find_elements(By.CSS_SELECTOR, "ul.select_list a.option")]
        log(f"DEBUG 종료월 옵션(가시): {opts}"); raise RuntimeError(f"종료 월 '{m2}' 옵션을 못 찾았습니다.")
    time.sleep(0.2); _close_any_open_dropdowns(driver)

    log("기간 선택 완료: 월간 / 직접입력 / 사용자 지정")

def click_submit_and_wait_list(driver: webdriver.Chrome, timeout=20):
    # [조회하기] 클릭 → 리스트 로드 대기
    submit = WebDriverWait(driver, timeout).until(
        EC.element_to_be_clickable((By.CSS_SELECTOR, "a.btn_submit"))
    )
    submit._parent.execute_script("arguments[0].scrollIntoView({block:'center'});", submit)
    time.sleep(0.1)
    try:
        submit.click()
    except ElementClickInterceptedException:
        submit._parent.execute_script("arguments[0].click();", submit)

    WebDriverWait(driver, timeout).until(
        EC.presence_of_all_elements_located((By.CSS_SELECTOR, "ul.rank_top1000_list li"))
    )
    time.sleep(0.2)
    log("조회 완료 → 리스트 로드 OK")

# ---------------------- 페이지 수집 ----------------------
def get_page_info(driver: webdriver.Chrome) -> Tuple[int, int]:
    """
    <span class='page_info'><em>1</em>/25</span>
    """
    info = driver.find_element(By.CSS_SELECTOR, ".rank_top1000 .page_info").text.strip()
    m = re.search(r"(\d+)\s*/\s*(\d+)", info)
    if not m: return (1, 1)
    return (int(m.group(1)), int(m.group(2)))

def extract_current_page(driver: webdriver.Chrome) -> List[Tuple[int, str]]:
    items = driver.find_elements(By.CSS_SELECTOR, "ul.rank_top1000_list li")
    out = []
    for i, li in enumerate(items, 1):
        try:
            title = li.find_element(By.CSS_SELECTOR, ".title").text.strip()
        except NoSuchElementException:
            title = (li.text or "").strip()
        if title:
            out.append((i, title))
    return out

def go_next_page(driver: webdriver.Chrome, timeout=12, retries=2) -> bool:
    """
    페이지 넘김을 페이지 번호(em) 변화로 판정.
    클릭 실패 시 JS 클릭 보조, 느린 경우 재시도.
    """
    def _cur_page():
        em = driver.find_element(By.CSS_SELECTOR, ".rank_top1000 .page_info em").text.strip()
        return int(re.search(r"(\d+)", em).group(1))

    cur_page = _cur_page()
    next_btn = driver.find_element(By.CSS_SELECTOR, ".rank_top1000 .btn_page_next")
    for attempt in range(retries+1):
        try:
            next_btn._parent.execute_script("arguments[0].scrollIntoView({block:'center'});", next_btn)
            time.sleep(0.08)
            try:
                next_btn.click()
            except Exception:
                next_btn._parent.execute_script("arguments[0].click();", next_btn)

            WebDriverWait(driver, timeout).until(lambda d: _cur_page() > cur_page)
            WebDriverWait(driver, timeout).until(
                EC.presence_of_all_elements_located((By.CSS_SELECTOR, "ul.rank_top1000_list li"))
            )
            time.sleep(0.15)
            return True
        except Exception:
            if attempt < retries:
                time.sleep(0.4)
                continue
            return False

def crawl_top500(driver: webdriver.Chrome, max_pages: int = 25) -> pd.DataFrame:
    all_rows: List[Tuple[int, str, int]] = []
    cur, total = get_page_info(driver)
    log(f"페이지 상태: {cur}/{total}")
    total_pages = min(total, max_pages)

    for _ in range(total_pages):
        cur, total = get_page_info(driver)
        rows = extract_current_page(driver)
        for r, k in rows:
            all_rows.append((r, k, cur))
        log(f"{cur}페이지 수집: {len(rows)}건 (누적 {len(all_rows)}건)")
        if cur >= total_pages:
            break
        if not go_next_page(driver):
            log("다음 페이지 이동 실패. 중단합니다.")
            break

    # 페이지 내 순위를 절대 순위로 변환(페이지당 20개 가정)
    df = pd.DataFrame(all_rows, columns=["rank_in_page", "keyword", "page"])
    df["rank"] = (df["page"] - 1) * 20 + df["rank_in_page"]
    df = df.sort_values("rank").drop(columns=["rank_in_page"]).reset_index(drop=True)
    # 안전장치: 1~500 범위만
    df = df[df["rank"].between(1, 500)]
    return df

# ---------------------- 저장 ----------------------
def save_outputs(df: pd.DataFrame, out_dir="data", fmt: str="both") -> Tuple[Optional[str], Optional[str]]:
    ensure_dir(out_dir)
    base = f"top500_{ts()}"
    csv_path = os.path.join(out_dir, base + ".csv")
    xlsx_path = os.path.join(out_dir, base + ".xlsx")

    csv_p = xlsx_p = None
    if fmt in ("csv", "both"):
        df.to_csv(csv_path, index=False, quoting=csv.QUOTE_MINIMAL)
        log(f"저장 완료: {csv_path}"); csv_p = csv_path
    if fmt in ("xlsx", "both"):
        with pd.ExcelWriter(xlsx_path, engine="openpyxl") as w:
            df.to_excel(w, index=False, sheet_name="top500")
        log(f"저장 완료: {xlsx_path}"); xlsx_p = xlsx_path
    return csv_p, xlsx_p

def clean_keywords(df: pd.DataFrame) -> pd.DataFrame:
    """
    keyword 컬럼 정제:
    - 선행 숫자와 구분자(.,),-: 등) 제거
    - 개행/탭 제거
    - 다중 공백 -> 단일 공백
    - 앞뒤 공백 제거
    """
    if "keyword" not in df.columns:
        return df

    s = df["keyword"].astype(str)

    # 1) 줄바꿈/탭 제거
    s = s.str.replace(r"[\r\n\t]+", " ", regex=True)

    # 2) 선행 숫자 + 선택적 구분자/공백 제거 (예: "12. ", "1)", "01 - ", "3:  ", "7  ")
    s = s.str.replace(r"^\s*\d+\s*[\.\)\-:]*\s*", "", regex=True)

    # 3) 다중 공백 축소
    s = s.str.replace(r"\s{2,}", " ", regex=True)

    # 4) 좌우 공백 제거
    s = s.str.strip()

    df = df.copy()
    df["keyword"] = s
    return df

# ---------------------- main ----------------------
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--cat1", type=str, required=True, help="1분류 표시 텍스트 (예: 패션의류)")
    ap.add_argument("--cat2", type=str, default=None, help="2분류 표시 텍스트 (선택)")
    ap.add_argument("--cat3", type=str, default=None, help="3분류 표시 텍스트 (선택)")
    ap.add_argument("--start_ym", type=str, required=True, help="시작 연월: YYYY-MM")
    ap.add_argument("--end_ym", type=str, required=True, help="종료 연월: YYYY-MM")
    ap.add_argument("--headless", action="store_true", help="헤드리스 모드")
    ap.add_argument("--out_dir", type=str, default="data", help="저장 폴더")
    ap.add_argument("--out_fmt", type=str, default="both", choices=["csv","xlsx","both"], help="저장 형식")
    args = ap.parse_args()

    # 입력 유효성
    try:
        y1, m1 = parse_ym(args.start_ym)
        y2, m2 = parse_ym(args.end_ym)
        # 논리 순서 확인
        d1 = datetime.strptime(args.start_ym, "%Y-%m")
        d2 = datetime.strptime(args.end_ym, "%Y-%m")
        if d1 > d2:
            raise ValueError("start_ym 이 end_ym 보다 클 수 없습니다.")
    except Exception as e:
        print("입력 오류:", e)
        sys.exit(2)

    driver = create_driver(headless=args.headless)
    try:
        driver.get(URL)
        wait_ready(driver)
        time.sleep(1.0)  # UI 및 드롭다운 데이터 로딩 여유

        set_category(driver, args.cat1, args.cat2, args.cat3)
        set_period_monthly_custom_range(driver, args.start_ym, args.end_ym)
        click_submit_and_wait_list(driver)

        df = crawl_top500(driver, max_pages=25)
        if df.empty:
            log("❌ 수집 결과가 비었습니다. 카테고리/기간/페이지네이션을 재점검하세요.")
            return
        # ★ 키워드 정제 적용
        df = clean_keywords(df)

        # (선택) 정제 후 공란/결측 제거
        df = df[df["keyword"].astype(str).str.len() > 0]

        # 중복 제거(안전)
        df = df.drop_duplicates(subset=["rank", "keyword"])
        log(f"총 수집 개수: {len(df)}")

        save_outputs(df, out_dir=args.out_dir, fmt=args.out_fmt)

    finally:
        try:
            driver.quit()
        except Exception:
            pass

if __name__ == "__main__":
    main()
