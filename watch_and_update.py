# -*- coding: utf-8 -*-
"""
雙檔自動監控：同時監控主檔《櫃別交易明細表.xlsx》與即時更新檔《櫃別交易明細表1.xlsx》。
任一檔案變動時，只把《櫃別交易明細表1.xlsx》的新單併入主檔計算，並自動：
1. 更新 GitHub Pages 網站 data.json 並 git commit & push 上線
2. 同步更新 3 頁版 Word 報表 (.docx)
"""
import argparse
import hashlib
import os
import subprocess
import sys
import time
from datetime import datetime

PYTHON_EXE = sys.executable
SITE_DIR = os.path.dirname(os.path.abspath(__file__))
UPDATE_SITE_PY = os.path.join(SITE_DIR, 'update_site_data.py')
BUILD_WORD_PY = r'C:\Users\User\.gemini\config\skills\sales-sculpt-word-report\scripts\build_sales_sculpt_word.py'
WORD_FALLBACK_DIR = os.path.join(SITE_DIR, 'word_reports')


def now_str():
    return datetime.now().strftime('%H:%M:%S')


def file_sha256(path):
    if not path or not os.path.isfile(path):
        return None
    try:
        h = hashlib.sha256()
        with open(path, 'rb') as f:
            while True:
                chunk = f.read(65536)
                if not chunk:
                    break
                h.update(chunk)
        return h.hexdigest()
    except OSError:
        return None


def wait_until_stable(path, settle_sec=2.0, max_wait=20.0):
    deadline = time.time() + max_wait
    prev = None
    stable_since = None
    while time.time() < deadline:
        h = file_sha256(path)
        if h is not None and h == prev:
            if stable_since is None:
                stable_since = time.time()
            elif time.time() - stable_since >= settle_sec:
                return h
        else:
            prev = h
            stable_since = None
        time.sleep(0.5)
    return prev


def run_updates(base_path, delta_path, update_word=True):
    print(f'[{now_str()}] 偵測到檔案更新，開始合併計算並發布...', flush=True)

    # 1. Update multi-day data.json & push to GitHub Pages
    res_web = subprocess.run(
        [PYTHON_EXE, UPDATE_SITE_PY, '--input', base_path, '--delta', delta_path, '--site-dir', SITE_DIR, '--push'],
        capture_output=True, text=True, encoding='utf-8', errors='replace'
    )
    if res_web.stdout:
        for line in res_web.stdout.strip().splitlines():
            print(f'  [WEB] {line}', flush=True)
    if res_web.returncode != 0:
        print(f'  [WEB ERROR rc={res_web.returncode}] {res_web.stderr.strip()}', flush=True)

    # 2. Update 3-page Word report (use delta file if present & non-empty, else base file)
    word_src = delta_path if (delta_path and os.path.isfile(delta_path)) else base_path
    if update_word and os.path.isfile(BUILD_WORD_PY) and os.path.isfile(word_src):
        os.makedirs(WORD_FALLBACK_DIR, exist_ok=True)
        out_dir = os.path.dirname(os.path.abspath(base_path))
        res_word = subprocess.run(
            [PYTHON_EXE, BUILD_WORD_PY, '--input', word_src, '--output-dir', out_dir, '--fallback-dir', WORD_FALLBACK_DIR],
            capture_output=True, text=True, encoding='utf-8', errors='replace'
        )
        for line in (res_word.stdout or '').splitlines():
            if line.startswith(('SAVED_PATH:', 'DATE:', 'TOTAL:', 'TARGET_WRITE_BLOCKED:')):
                print(f'  [WORD] {line}', flush=True)
        if res_word.returncode != 0:
            print(f'  [WORD ERROR rc={res_word.returncode}] {res_word.stderr.strip()}', flush=True)

    print(f'[{now_str()}] 自動更新結束，繼續監控雙檔中...\n', flush=True)


def main():
    parser = argparse.ArgumentParser(description='自動雙檔監控主檔與即時更新檔並推送至 GitHub Pages')
    parser.add_argument('--watch', '-w', default=r'C:\Users\User\Pictures\明成\櫃別交易明細表.xlsx', help='歷史主檔路徑')
    parser.add_argument('--delta', '-u', default=r'C:\Users\User\Pictures\明成\櫃別交易明細表1.xlsx', help='即時更新檔路徑（只併入新單）')
    parser.add_argument('--interval', type=float, default=3.0, help='輪詢秒數（預設 3 秒）')
    parser.add_argument('--run-on-start', action='store_true', help='啟動時立即執行一次更新')
    parser.add_argument('--no-word', action='store_true', help='僅更新網站，不更新 Word 報表')
    args = parser.parse_args()

    base_path = args.watch
    delta_path = args.delta

    print(f'[{now_str()}] 雙檔自動監控啟動', flush=True)
    print(f'  歷史主檔：{base_path}', flush=True)
    print(f'  即時新檔：{delta_path}（只併入新單，不重複計算）', flush=True)
    print(f'  檢查頻率：每 {args.interval} 秒', flush=True)

    last_base = file_sha256(base_path)
    last_delta = file_sha256(delta_path)
    print(f'[{now_str()}] 基準指紋：base={(last_base or "無")[:10]} | delta={(last_delta or "無")[:10]}', flush=True)

    if args.run_on_start and last_base:
        run_updates(base_path, delta_path, update_word=not args.no_word)

    while True:
        time.sleep(args.interval)
        cur_base = file_sha256(base_path)
        cur_delta = file_sha256(delta_path)

        changed_file = None
        if cur_base and cur_base != last_base:
            changed_file = base_path
        elif cur_delta and cur_delta != last_delta:
            changed_file = delta_path

        if changed_file:
            stable_h = wait_until_stable(changed_file, settle_sec=2.0, max_wait=20.0)
            if not stable_h:
                continue
            new_base = file_sha256(base_path)
            new_delta = file_sha256(delta_path)
            if new_base != last_base or new_delta != last_delta:
                last_base = new_base
                last_delta = new_delta
                if last_base:
                    run_updates(base_path, delta_path, update_word=not args.no_word)


if __name__ == '__main__':
    try:
        main()
    except KeyboardInterrupt:
        print(f'\n[{now_str()}] 監控已停止。')
