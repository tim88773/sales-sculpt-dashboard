# -*- coding: utf-8 -*-
"""
從《櫃別交易明細表.xlsx》產生 GitHub Pages 儀表板所需的 data.json，
並可選擇自動 git commit & push 上線。
"""
import argparse
import json
import os
import re
import subprocess
import sys
from collections import defaultdict
from datetime import datetime

# Reuse the exact parsing & summarization logic from the installed skill
SKILL_SCRIPTS = r'C:\Users\User\.gemini\config\skills\sales-sculpt-word-report\scripts'
if SKILL_SCRIPTS not in sys.path:
    sys.path.insert(0, SKILL_SCRIPTS)

import build_sales_sculpt_word as core


def build_dashboard_json(src_path, target_codes, merge_activity=True):
    records, meta = core.read_raw_records(src_path, set(target_codes), merge_activity_alias=merge_activity)
    other_sculpt = meta['other_sculpt_styles']
    stores = meta['stores']

    all_sum = core.summarize_staff(records, target_codes, other_sculpt, None)
    store_sums = [
        {
            'store': s,
            'sales': d['tot_sales'],
            'net_orders': d['u_net'],
            'aov': d['u_aov'],
            'target_qty': d['tot_t'],
            'other_qty': d['tot_o'],
            'all_sculpt': d['tot_all_sculpt'],
        }
        for s in stores
        for d in [core.summarize_staff(records, target_codes, other_sculpt, s)]
    ]

    date_display = meta['date_range'] or (records[0]['date'] if records else '')
    if '～' in date_display:
        p1, p2 = [x.strip() for x in date_display.split('～', 1)]
        if p1 == p2:
            date_display = p1

    # Build SKU breakdown helper
    def build_sku_list(styles):
        out = []
        for st in styles:
            srecs = [r for r in records if r['style'] == st]
            qty = sum(r['qty'] for r in srecs)
            amt = sum(r['sub'] for r in srecs)
            names = sorted(set(r['name'] for r in srecs))
            by_st = defaultdict(int)
            for r in srecs:
                by_st[r['staff']] += r['qty']
            sellers = [
                {'staff': k, 'qty': v}
                for k, v in sorted(by_st.items(), key=lambda x: (-x[1], x[0]))
                if v != 0
            ]
            out.append({
                'code': st,
                'name': ' / '.join(names) if names else '（當日無銷售）',
                'short_label': core.SKU_SHORT_LABEL.get(st, st).replace('\n', ' '),
                'qty': qty,
                'amount': amt,
                'sellers': sellers,
            })
        return out

    target_skus = build_sku_list(target_codes)
    other_sorted = sorted(other_sculpt, key=lambda s: (-sum(r['qty'] for r in records if r['style'] == s), s))
    other_skus = build_sku_list(other_sorted)

    staff_list = []
    for idx, r in enumerate(all_sum['rows'], 1):
        active_items = [
            {'code': tc, 'qty': r['tc'][tc]}
            for tc in target_codes
            if r['tc'][tc] != 0
        ]
        staff_list.append({
            'rank': idx,
            'name': r['staff'],
            'sales': r['sales'],
            'net_orders': r['net_cnt'],
            'pos_orders': r['pos_cnt'],
            'neg_orders': r['neg_cnt'],
            'zero_orders': r['zero_cnt'],
            'aov': r['aov'],
            'target_qty': r['t_tot'],
            'other_qty': r['o_tot'],
            'all_sculpt': r['all_sculpt'],
            'target_map': {tc: r['tc'][tc] for tc in all_sum['active_tc']},
            'target_items': active_items,
        })

    # Notes
    store_reconcile = ' ＋ '.join(f'{s["store"]} {s["sales"]:,} 元' for s in store_sums)
    notes = [
        f'總業績對帳一致：{store_reconcile} ＝ 全區合計 {all_sum["tot_sales"]:,} 元。',
    ]
    if meta['merged_aliases']:
        parts = []
        for orig, tgt, amt, olist in meta['merged_aliases']:
            o_str = '、'.join(f'[{st}] {oid}' for st, oid in olist)
            parts.append(f'「{orig}」（{amt:,} 元，單號 {o_str}）已併入「{tgt}」')
        notes.append('同人代號歸戶：' + '；'.join(parts) + '。')
    notes.append('款號精準比對：取 13 碼商品代號第 3–8 碼去除前導 0 比對，避免 R8020/R80201、R8023/R80231、R8051/R80511 重複計數。')
    if all_sum['shared_orders']:
        sh_str = '；'.join(f'[{st}] {oid}（{"＋".join(stfs)}）' for st, oid, stfs in all_sum['shared_orders'])
        notes.append(f'多人共單（{len(all_sum["shared_orders"])} 筆）：{sh_str}，業績依明細歸屬各人，「實單合計」已扣除重複。')
    notes.append(f'有效單數（淨）＝ 正單 － 退單，排除 {all_sum["u_zero"]} 筆 0 元單（贈品補領、同價換貨、補銷備品）。')

    return {
        'meta': {
            'company': meta['company'],
            'title': '人員業績、客單與雕塑件數即時看板',
            'date': date_display,
            'print_time': meta['print_time'],
            'generated_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'record_count': len(records),
            'stores': stores,
            'source_file': os.path.basename(src_path),
        },
        'summary': {
            'total_sales': all_sum['tot_sales'],
            'staff_order_sum': all_sum['tot_net'],
            'staff_aov': all_sum['tot_aov'],
            'unique_orders': all_sum['u_net'],
            'unique_aov': all_sum['u_aov'],
            'target_qty': all_sum['tot_t'],
            'target_amount': sum(x['amount'] for x in target_skus),
            'other_qty': all_sum['tot_o'],
            'other_amount': sum(x['amount'] for x in other_skus),
            'all_sculpt': all_sum['tot_all_sculpt'],
            'staff_count': len(staff_list),
            'target_codes': target_codes,
            'active_target_codes': all_sum['active_tc'],
            'zero_target_codes': [tc for tc in target_codes if all_sum['tot_tc'][tc] == 0],
            'stores': store_sums,
        },
        'staff': staff_list,
        'target_skus': target_skus,
        'other_skus': other_skus,
        'notes': notes,
    }


def main():
    parser = argparse.ArgumentParser(description='更新 GitHub Pages 業績雕塑儀表板資料並可選擇推送上線')
    parser.add_argument('--input', '-i', default=r'C:\Users\User\Pictures\明成\櫃別交易明細表.xlsx', help='來源 Excel 路徑')
    parser.add_argument('--site-dir', '-d', default=os.path.dirname(os.path.abspath(__file__)), help='網站專案目錄')
    parser.add_argument('--codes', '-c', default=','.join(core.DEFAULT_TARGET_CODES), help='指定雕塑款號清單')
    parser.add_argument('--push', action='store_true', help='更新後自動 git add / commit / push 到 GitHub')
    args = parser.parse_args()

    if not os.path.isfile(args.input):
        print(f'ERROR: 找不到來源 Excel：{args.input}', file=sys.stderr)
        sys.exit(1)

    target_codes = [x.strip().upper() for x in args.codes.split(',') if x.strip()]
    payload = build_dashboard_json(args.input, target_codes)

    out_json = os.path.join(args.site_dir, 'data.json')
    with open(out_json, 'w', encoding='utf-8') as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)

    s = payload['summary']
    m = payload['meta']
    print(f'UPDATED: {out_json}')
    print(f'DATE={m["date"]} | PRINT={m["print_time"]} | SALES={s["total_sales"]:,} | ORDERS={s["unique_orders"]} | AOV={s["unique_aov"]:,} | TARGET15={s["target_qty"]} | ALL_SCULPT={s["all_sculpt"]}')

    if args.push:
        msg = f'Update sales data ({m["date"]} {m["print_time"] or datetime.now().strftime("%H:%M")})'
        subprocess.run(['git', '-C', args.site_dir, 'add', 'data.json'], check=True)
        diff = subprocess.run(['git', '-C', args.site_dir, 'diff', '--cached', '--quiet'])
        if diff.returncode == 0:
            print('NO_CHANGES: data.json 沒有變動，無須推送。')
        else:
            subprocess.run(['git', '-C', args.site_dir, 'commit', '-m', msg], check=True)
            subprocess.run(['git', '-C', args.site_dir, 'push'], check=True)
            print('PUSHED: 已推送至 GitHub！約 30 秒內網站將自動更新。')


if __name__ == '__main__':
    main()
