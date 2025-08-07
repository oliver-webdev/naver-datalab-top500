# -*- coding: utf-8 -*-
"""
네이버 데이터랩 쇼핑인사이트 - 인기 키워드 TOP500 자동수집 (최종)
- 분류(1/2/3) 선택 → 기간 설정(기본: 월간/1년) → 조회 → 25페이지 순회 → CSV/XLSX 저장
- Anaconda + selenium + webdriver-manager + pandas + openpyxl 기준

사용 예)
  python src/crawl_top500.py --cat1 "패션의류" --cat2 "여성의류" --cat3 "티셔츠"
  python src/crawl_top500.py --cat1 "디지털/가전" --cat2 "컴퓨터" --cat3 "노트북" --headless
  # 기간 프리셋 변경(옵션): --period_unit monthly|weekly|daily, --period_range 1m|3m|1y
  python src/crawl_top500.py --cat1 "패션의류" --cat2 "여성의류" --period_unit monthly --period_range 1y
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

# ---------------------- 드롭다운/폼 조작 ----------------------
def _open_select_dropdown(select_el):
    btn = select_el.find_element(By.CSS_SELECTOR, ".select_btn")
    btn._parent.execute_script("arguments[0].scrollIntoView({block:'center'});", btn)
    time.sleep(0.1)
    btn.click()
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

def _get_inquiry_form_scope(driver, timeout=15):
    return WebDriverWait(driver, timeout).until(
        EC.presence_of_element_located((By.CSS_SELECTOR, ".section.insite_inquiry .insite_form"))
    )

def set_category(driver: webdriver.Chrome, cat1: Optional[str], cat2: Optional[str], cat3: Optional[str], timeout=20):
    log("카테고리 선택 시작")
    form_scope = _get_inquiry_form_scope(driver, timeout)
    category_block = form_scope.find_element(By.CSS_SELECTOR, ".form_row .set_period.category")

    def _selects():
        return category_block.find_elements(By.CSS_SELECTOR, ".select")

    # 1분류
    if cat1:
        sel1 = _selects()[0]
        _open_select_dropdown(sel1)
        chosen = _pick_option_in_select(sel1, option_text=cat1)
        if not chosen:
            raise RuntimeError(f"1분류 '{cat1}' 옵션을 찾지 못했습니다.")
        log(f"1분류 선택: {chosen}")

    time.sleep(0.25)

    # 2분류
    if cat2:
        selects = _selects()
        if len(selects) < 2:
            raise RuntimeError("2분류 드롭다운이 보이지 않습니다. 1분류 선택 결과를 확인하세요.")
        sel2 = selects[1]
        _open_select_dropdown(sel2)
        chosen = _pick_option_in_select(sel2, option_text=cat2)
        if not chosen:
            raise RuntimeError(f"2분류 '{cat2}' 옵션을 찾지 못했습니다.")
        log(f"2분류 선택: {chosen}")

    time.sleep(0.25)

    # 3분류 (없을 수 있음)
    if cat3:
        selects = _selects()
        if len(selects) < 3:
            raise RuntimeError("3분류 드롭다운이 보이지 않습니다. 해당 카테고리는 3분류가 없을 수 있습니다.")
        sel3 = selects[2]
        _open_select_dropdown(sel3)
        chosen = _pick_option_in_select(sel3, option_text=cat3)
        if not chosen:
            raise RuntimeError(f"3분류 '{cat3}' 옵션을 찾지 못했습니다.")
        log(f"3분류 선택: {chosen}")

def set_period(driver: webdriver.Chrome, unit: str="monthly", rng: str="1y", timeout=10):
    """
    unit: daily|weekly|monthly  (일간/주간/월간)
    rng:  1m|3m|1y              (1개월/3개월/1년)
    """
    display_unit = {"daily": "일간", "weekly": "주간", "monthly": "월간"}[unit]
    display_range = {"1m": "1개월", "3m": "3개월", "1y": "1년"}[rng]

    log(f"기간 설정 시작: {display_unit} / {display_range}")
    form_scope = _get_inquiry_form_scope(driver, timeout)

    # 1) 단위 드롭다운
    select_period = form_scope.find_element(By.CSS_SELECTOR, ".select.w4")
    btn = select_period.find_element(By.CSS_SELECTOR, ".select_btn")
    btn._parent.execute_script("arguments[0].scrollIntoView({block:'center'});", btn)
    btn.click()
    time.sleep(0.15)
    opts = select_period.find_elements(By.CSS_SELECTOR, "ul.select_list a.option")
    picked = False
    for o in opts:
        if o.text.strip() == display_unit:
            try:
                o.click()
            except ElementClickInterceptedException:
                o._parent.execute_script("arguments[0].click();", o)
            picked = True
            break
    if not picked:
        raise RuntimeError(f"기간 단위 '{display_unit}' 옵션을 찾지 못했습니다.")
    time.sleep(0.2)

    # 2) 범위 라벨 클릭
    labels = form_scope.find_elements(By.CSS_SELECTOR, "label.period")
    chosen = False
    for lbl in labels:
        if lbl.text.strip() == display_range:
            lbl._parent.execute_script("arguments[0].scrollIntoView({block:'center'});", lbl)
            time.sleep(0.05)
            try:
                lbl.click()
            except ElementClickInterceptedException:
                lbl._parent.execute_script("arguments[0].click();", lbl)
            chosen = True
            break
    if not chosen:
        raise RuntimeError(f"기간 범위 '{display_range}' 라벨을 찾지 못했습니다.")
    time.sleep(0.3)
    log(f"기간 선택 완료: {display_unit} / {display_range}")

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

            WebDriverWait(driver, timeout).until(
                lambda d: _cur_page() > cur_page
            )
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

# ---------------------- main ----------------------
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--cat1", type=str, required=True, help="1분류 표시 텍스트 (예: 패션의류)")
    ap.add_argument("--cat2", type=str, default=None, help="2분류 표시 텍스트 (선택)")
    ap.add_argument("--cat3", type=str, default=None, help="3분류 표시 텍스트 (선택)")
    ap.add_argument("--period_unit", type=str, default="monthly", choices=["daily","weekly","monthly"],
                    help="기간 단위: daily(일간)/weekly(주간)/monthly(월간)")
    ap.add_argument("--period_range", type=str, default="1y", choices=["1m","3m","1y"],
                    help="기간 범위: 1m/3m/1y (기본 1y)")
    ap.add_argument("--headless", action="store_true", help="헤드리스 모드")
    ap.add_argument("--out_dir", type=str, default="data", help="저장 폴더")
    ap.add_argument("--out_fmt", type=str, default="both", choices=["csv","xlsx","both"], help="저장 형식")
    args = ap.parse_args()

    driver = create_driver(headless=args.headless)
    try:
        driver.get(URL)
        wait_ready(driver)
        time.sleep(0.6)

        set_category(driver, args.cat1, args.cat2, args.cat3)
        set_period(driver, unit=args.period_unit, rng=args.period_range)  # 기본: 월간/1년
        click_submit_and_wait_list(driver)

        df = crawl_top500(driver, max_pages=25)
        if df.empty:
            log("❌ 수집 결과가 비었습니다. 카테고리/기간/페이지네이션을 재점검하세요.")
            return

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
