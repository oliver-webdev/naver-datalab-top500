# -*- coding: utf-8 -*-
"""
네이버 데이터랩 쇼핑인사이트 - 인기 키워드 TOP500 크롤러
- 1/2/3분류 선택 → [조회하기] 클릭 → TOP500 25페이지 순회 → CSV/XLSX 저장
- 사용법:
    python src/crawl_top500.py --cat1 "패션의류" --cat2 "여성의류" --cat3 "티셔츠" --headless
    (cat2, cat3는 선택. 사이트 구조상 3분류가 없는 카테고리도 있음)
"""

import os, sys, time, csv, argparse, re
from datetime import datetime
from typing import List, Optional, Tuple

import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, NoSuchElementException, StaleElementReferenceException
from webdriver_manager.chrome import ChromeDriverManager

URL = "https://datalab.naver.com/shoppingInsight/sCategory.naver"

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
    driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=opts)
    return driver

def wait_ready(driver: webdriver.Chrome, timeout=20):
    WebDriverWait(driver, timeout).until(
        EC.presence_of_element_located((By.CSS_SELECTOR, "#content"))
    )

# ---------- 카테고리 드롭다운 조작 ----------
def _open_select_dropdown(select_el):
    # 드롭다운 열기(토글 버튼 클릭)
    btn = select_el.find_element(By.CSS_SELECTOR, ".select_btn")
    driver = select_el.parent  # type: ignore
    driver = btn._parent
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btn)
    time.sleep(0.1)
    btn.click()
    time.sleep(0.2)

def _pick_option_in_select(select_el, option_text: Optional[str]=None, data_cid: Optional[str]=None) -> Optional[str]:
    """
    option_text 또는 data_cid 중 하나로 선택. 성공 시 선택된 표시 텍스트 반환
    """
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
    # 클릭
    target.click()
    time.sleep(0.25)
    # 현재 선택된 라벨 읽기
    try:
        label = select_el.find_element(By.CSS_SELECTOR, ".select_btn").text.strip()
    except Exception:
        label = option_text or data_cid or ""
    return label

def set_category(driver: webdriver.Chrome, cat1: Optional[str], cat2: Optional[str], cat3: Optional[str], timeout=20):
    """
    상단 '분야' 폼에서 1/2/3분류 순서대로 선택
    - cat1, cat2, cat3는 표시 텍스트(예: '패션의류', '여성의류', '티셔츠')
    - 일부 카테고리는 3분류가 없을 수 있음
    """
    log("카테고리 선택 시작")
    # '분야' 섹션 내 드롭다운 컨테이너
    # CSS 구조: div.set_period.category 내부에 .select 가 1분류, 2분류, (선택시) 3분류 순으로 배치됨
    form_scope = WebDriverWait(driver, timeout).until(
        EC.presence_of_element_located((By.CSS_SELECTOR, ".section.insite_inquiry .insite_form"))
    )
    # 첫 번째 '분야' 블럭(상단)
    category_block = form_scope.find_element(By.CSS_SELECTOR, ".form_row .set_period.category")

    def _get_selects():
        return category_block.find_elements(By.CSS_SELECTOR, ".select")

    # 1분류
    if cat1:
        selects = _get_selects()
        sel1 = selects[0]
        _open_select_dropdown(sel1)
        chosen = _pick_option_in_select(sel1, option_text=cat1)
        if not chosen:
            raise RuntimeError(f"1분류 '{cat1}' 옵션을 찾지 못했습니다.")
        log(f"1분류 선택: {chosen}")

    time.sleep(0.3)
    # 2분류 (선택 시 2분류 드롭이 나타남)
    if cat2:
        selects = _get_selects()
        if len(selects) < 2:
            raise RuntimeError("2분류 드롭다운이 보이지 않습니다. 1분류 선택 결과를 확인하세요.")
        sel2 = selects[1]
        _open_select_dropdown(sel2)
        chosen = _pick_option_in_select(sel2, option_text=cat2)
        if not chosen:
            raise RuntimeError(f"2분류 '{cat2}' 옵션을 찾지 못했습니다.")
        log(f"2분류 선택: {chosen}")

    time.sleep(0.3)
    # 3분류 (카테고리에 따라 나타나지 않을 수 있음)
    if cat3:
        selects = _get_selects()
        if len(selects) < 3:
            raise RuntimeError("3분류 드롭다운이 보이지 않습니다. 해당 카테고리는 3분류가 없을 수 있습니다.")
        sel3 = selects[2]
        _open_select_dropdown(sel3)
        chosen = _pick_option_in_select(sel3, option_text=cat3)
        if not chosen:
            raise RuntimeError(f"3분류 '{cat3}' 옵션을 찾지 못했습니다.")
        log(f"3분류 선택: {chosen}")

def click_submit_and_wait_list(driver: webdriver.Chrome, timeout=20):
    # [조회하기] 클릭
    submit = WebDriverWait(driver, timeout).until(
        EC.element_to_be_clickable((By.CSS_SELECTOR, "a.btn_submit"))
    )
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", submit)
    time.sleep(0.1)
    submit.click()
    # 리스트 로딩 대기
    WebDriverWait(driver, timeout).until(
        EC.presence_of_all_elements_located((By.CSS_SELECTOR, "ul.rank_top1000_list li"))
    )
    # 로딩 안정화
    time.sleep(0.3)
    log("조회 완료 → 리스트 로드 OK")

def extract_current_page(driver: webdriver.Chrome) -> List[Tuple[int, str]]:
    items = driver.find_elements(By.CSS_SELECTOR, "ul.rank_top1000_list li")
    out = []
    for i, li in enumerate(items, 1):
        # 순위(페이지 내 1~20 등)와 키워드 텍스트
        try:
            title = li.find_element(By.CSS_SELECTOR, ".title").text.strip()
        except NoSuchElementException:
            title = (li.text or "").strip()
        if not title:
            continue
        out.append((i, title))
    return out

def get_page_info(driver: webdriver.Chrome) -> Tuple[int, int]:
    """
    페이지 인디케이터: <span class='page_info'><em>1</em>/25</span>
    """
    info = driver.find_element(By.CSS_SELECTOR, ".rank_top1000 .page_info").text.strip()
    m = re.search(r"(\d+)\s*/\s*(\d+)", info)
    if not m:
        return (1, 1)
    return (int(m.group(1)), int(m.group(2)))

def go_next_page(driver: webdriver.Chrome, timeout=10) -> bool:
    import re
    # 현재 페이지 번호 읽기: <span class='page_info'><em>1</em>/25</span>
    try:
        info_el = driver.find_element(By.CSS_SELECTOR, ".rank_top1000 .page_info")
        cur_txt = info_el.text.strip()  # e.g., "1/25"
        m = re.search(r"(\d+)\s*/\s*(\d+)", cur_txt)
        cur_page = int(m.group(1)) if m else 1
    except Exception:
        cur_page = 1

    # 다음 버튼 요소
    next_btn = driver.find_element(By.CSS_SELECTOR, ".rank_top1000 .btn_page_next")
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", next_btn)
    time.sleep(0.1)

    # 클릭 시도: 기본 click → JS click 2단계
    try:
        next_btn.click()
    except Exception:
        driver.execute_script("arguments[0].click();", next_btn)

    # "페이지 번호(em)"가 바뀔 때까지 대기
    try:
        WebDriverWait(driver, timeout).until(
            lambda d: int(re.search(r"(\d+)", d.find_element(By.CSS_SELECTOR, ".rank_top1000 .page_info em").text).group(1)) > cur_page
        )
        # 리스트 li가 다시 채워질 때까지도 한 번 더 대기
        WebDriverWait(driver, timeout).until(
            EC.presence_of_all_elements_located((By.CSS_SELECTOR, "ul.rank_top1000_list li"))
        )
        time.sleep(0.2)
        return True
    except Exception:
        return False

def crawl_top500(driver: webdriver.Chrome, max_pages: int = 25) -> pd.DataFrame:
    all_rows: List[Tuple[int, str, int]] = []  # (rank_in_page, keyword, page_no)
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
    return df

def save_outputs(df: pd.DataFrame, out_dir="data") -> str:
    ensure_dir(out_dir)
    base = f"top500_{ts()}"
    csv_path = os.path.join(out_dir, base + ".csv")
    xlsx_path = os.path.join(out_dir, base + ".xlsx")
    df.to_csv(csv_path, index=False, quoting=csv.QUOTE_MINIMAL)
    with pd.ExcelWriter(xlsx_path, engine="openpyxl") as w:
        df.to_excel(w, index=False, sheet_name="top500")
    log(f"저장 완료: {csv_path}")
    log(f"저장 완료: {xlsx_path}")
    return csv_path

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--cat1", type=str, default="패션의류", help="1분류 표시 텍스트")
    ap.add_argument("--cat2", type=str, default=None, help="2분류 표시 텍스트(선택)")
    ap.add_argument("--cat3", type=str, default=None, help="3분류 표시 텍스트(선택)")
    ap.add_argument("--headless", action="store_true", help="헤드리스 모드")
    args = ap.parse_args()

    driver = create_driver(headless=args.headless)
    try:
        driver.get(URL)
        wait_ready(driver)
        time.sleep(0.6)

        # 카테고리 선택 → 조회 → 로드 대기
        set_category(driver, args.cat1, args.cat2, args.cat3)
        click_submit_and_wait_list(driver)

        # TOP500 순회 수집
        df = crawl_top500(driver, max_pages=25)

        if df.empty:
            log("❌ 수집 결과가 비었습니다. 카테고리 선택/페이지네이션을 재점검하세요.")
            return

        # 키워드 중복 제거(안전성)
        df = df.drop_duplicates(subset=["rank", "keyword"])
        # 1~500 범위만 남김
        df = df[df["rank"].between(1, 500)]

        log(f"총 수집 개수: {len(df)}")
        save_outputs(df)

    finally:
        driver.quit()

if __name__ == "__main__":
    main()
