# -*- coding: utf-8 -*-
"""
배치 실행 스크립트
- targets.json에 정의된 여러 카테고리/기간 조합을 순차 실행
- crawl_top500.py의 main 함수를 그대로 호출
"""

import json
import os
import sys
import traceback
from datetime import datetime
from pathlib import Path
import subprocess

# === 설정 ===
PYTHON_BIN = "/opt/anaconda3/envs/datalab/bin/python"  # 가상환경 Python 경로
CRAWL_SCRIPT = "/Users/jeonsubeen/develop/naver_datalab_top500/src/crawl_top500.py"
TARGETS_FILE = "/Users/jeonsubeen/develop/naver_datalab_top500/targets.json"

# === 로깅 ===
def log(msg):
    print(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}", flush=True)

# === 실행 ===
def main():
    if not os.path.exists(TARGETS_FILE):
        print(f"❌ {TARGETS_FILE} 파일을 찾을 수 없습니다.")
        sys.exit(1)

    with open(TARGETS_FILE, "r", encoding="utf-8") as f:
        targets = json.load(f)

    if not isinstance(targets, list) or not targets:
        print("❌ targets.json 형식 오류: 리스트 형태여야 하며, 최소 1개 이상의 항목이 필요합니다.")
        sys.exit(1)

    log(f"총 {len(targets)}개 조합 실행 시작")

    for idx, t in enumerate(targets, start=1):
        try:
            cmd = [
                PYTHON_BIN, CRAWL_SCRIPT,
                "--cat1", t["cat1"],
                "--start_ym", t["start_ym"],
                "--end_ym", t["end_ym"],
                "--headless",  # 필요 시 주석처리 가능
                "--out_dir", "data_batch"
            ]
            if t.get("cat2"): cmd += ["--cat2", t["cat2"]]
            if t.get("cat3"): cmd += ["--cat3", t["cat3"]]

            log(f"[{idx}/{len(targets)}] 실행: {t['cat1']} / {t.get('cat2','-')} / {t.get('cat3','-')} "
                f"{t['start_ym']} ~ {t['end_ym']}")

            subprocess.run(cmd, check=True)

        except subprocess.CalledProcessError as e:
            log(f"❌ [{idx}] 실행 실패: {e}")
        except Exception:
            log(f"❌ [{idx}] 예외 발생")
            traceback.print_exc()

    log("✅ 배치 실행 완료")

if __name__ == "__main__":
    main()
