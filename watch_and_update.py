# -*- coding: utf-8 -*-
"""
監控《櫃別交易明細表.xlsx》，偵測檔案內容更新後自動：
1. 更新 GitHub Pages 網站 data.json 並自動 git commit & push 上線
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
    """Read file hash safely; returns None if file is temporarily locked or unreadable."""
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
    """Wait until file size and hash stop changing (ERP/Excel finished writing)."""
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


def run_updates(excel_path, update_word=True):
    print(f'[{now_str()}] 偵測到檔案更新，開始重新統計與發布...', flush=True)

    # 1. Update data.json & push to GitHub Pages
    res_web = subprocess.run(
        [PYTHON_EXE, UPDATE_SITE_PY, '--input', excel_path, '--site-dir', SITE_DIR, '--push'],
        capture_output=True, text=True, encoding='utf-8', errors='replace'
    )
    if res_web.stdout:
        for line in res_web.stdout.strip().splitlines():
            print(f'  [WEB] {line}', flush=True)
    if res_web.returncode != 0:
        print(f'  [WEB ERROR rc={res_web.returncode}] {res_web.stderr.strip()}', flush=True)

    # 2. Update 3-page Word report
    if update_word and os.path.isfile(BUILD_WORD_PY):
        os.makedirs(WORD_FALLBACK_DIR, exist_ok=True)
        out_dir = os.path.dirname(os.path.abspath(excel_path))
        res_word = subprocess.run(
            [PYTHON_EXE, BUILD_WORD_PY, '--input', excel_path, '--output-dir', out_dir, '--fallback-dir', WORD_FALLBACK_DIR],
            capture_output=True, text=True, encoding='utf-8', errors='replace'
        )
        for line in (res_word.stdout or '').splitlines():
            if line.startswith(('SAVED_PATH:', 'DATE:', 'TOTAL:', 'TARGET_WRITE_BLOCKED:')):
                print(f'  [WORD] {line}', flush=True)
        if res_word.returncode != 0:
            print(f'  [WORD ERROR rc={res_word.returncode}] {res_word.stderr.strip()}', flush=True)

    print(f'[{now_str()}] 本次自動更新流程結束，繼續監控中...\n', flush=True)


def main():
    parser = argparse.ArgumentParser(description='自動監控《櫃別交易明細表.xlsx》並推送更新至 GitHub Pages 與 Word')
    parser.add_argument('--watch', '-w', default=r'C:\Users\User\Pictures\明成\櫃別交易明細表.xlsx', help='要監控的 Excel 路徑')
    parser.add_argument('--interval', type=float, default=3.0, help='輪詢秒數（預設 3 秒）')
    parser.add_argument('--run-on-start', action='store_true', help='啟動時立即執行一次更新')
    parser.add_argument('--no-word', action='store_true', help='僅更新網站，不更新 Word 報表')
    args = parser.parse_args()

    watch_path = args.watch
    print(f'[{now_str()}] 自動監控啟動', flush=True)
    print(f'  監控檔案：{watch_path}', flush=True)
    print(f'  檢查頻率：每 {args.interval} 秒', flush=True)
    print(f'  網站目錄：{SITE_DIR}', flush=True)
    print(f'  Word 備援：{WORD_FALLBACK_DIR}', flush=True)

    last_hash = file_sha256(watch_path) if os.path.isfile(watch_path) else None
    if last_hash:
        print(f'[{now_str()}] 目前檔案基準指紋：{last_hash[:12]}...（等待新檔案寫入）', flush=True)
    else:
        print(f'[{now_str()}] 尚未偵測到檔案，等待檔案出現...', flush=True)

    if args.run_on_start and last_hash:
        run_updates(watch_path, update_word=not args.no_word)

    while True:
        time.sleep(args.interval)
        if not os.path.isfile(watch_path):
            continue
        cur_hash = file_sha256(watch_path)
        if cur_hash is None:
            continue
        if cur_hash != last_hash:
            stable_hash = wait_until_stable(watch_path, settle_sec=2.0, max_wait=20.0)
            if stable_hash and stable_hash != last_hash:
                last_hash = stable_hash
                run_updates(watch_path, update_word=not args.no_word)


if __name__ == '__main__':
    try:
        main()
    except KeyboardInterrupt:
        print(f'\n[{now_str()}] 監控已停止。')
