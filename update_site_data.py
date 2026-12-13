# -*- coding: utf-8 -*-
"""
從主檔《櫃別交易明細表.xlsx》＋ 即時更新檔《櫃別交易明細表1.xlsx》（僅併入新單）
產生多日分天切換＋總目標進度之 GitHub Pages 儀表板 data.json，並可自動 git push 上線。
"""
import argparse
import json
import os
import subprocess
import sys
from collections import defaultdict
from datetime import datetime

SKILL_SCRIPTS = r'C:\Users\User\.gemini\config\skills\sales-sculpt-word-report\scripts'
if SKILL_SCRIPTS not in sys.path:
    sys.path.insert(0, SKILL_SCRIPTS)

import build_sales_sculpt_word as core

# 活動每日目標表（民國 115 年 / 2026 年 12 月）
DAILY_TARGETS = [
    {'date': '115/12/08', 'short': '12/08', 'weekday': '二', 'target': 840000},
    {'date': '115/12/09', 'short': '12/09', 'weekday': '三', 'target': 590000},
    {'date': '115/12/10', 'short': '12/10', 'weekday': '四', 'target': 540000},
    {'date': '115/12/11', 'short': '12/11', 'weekday': '五', 'target': 590000},
    {'date': '115/12/12', 'short': '12/12', 'weekday': '六', 'target': 980000},
    {'date': '115/12/13', 'short': '12/13', 'weekday': '日', 'target': 1080000},
    {'date': '115/12/14', 'short': '12/14', 'weekday': '一', 'target': 980000},
]
TARGET_BY_DATE = {d['date']: d for d in DAILY_TARGETS}
TOTAL_CAMPAIGN_TARGET = sum(d['target'] for d in DAILY_TARGETS)


def load_and_merge_records(base_path, delta_path, target_codes, merge_activity=True):
    """
    讀取主檔 base_path；若 delta_path 存在，只將 base_path 中尚未出現的
    (store, date, order_id) 新銷貨單明細加入合併處理。
    """
    target_set = set(target_codes)
    base_recs, base_meta = core.read_raw_records(base_path, target_set, merge_activity_alias=False)

    base_order_keys = set((r['store'], r['date'], r['order_id']) for r in base_recs)
    stores_order = list(base_meta['stores'])

    delta_info = {
        'used': False,
        'file': os.path.basename(delta_path) if delta_path else '',
        'added_orders': 0,
        'added_rows': 0,
        'print_time': '',
    }

    merged_recs = list(base_recs)
    if delta_path and os.path.isfile(delta_path):
        delta_recs, delta_meta = core.read_raw_records(delta_path, target_set, merge_activity_alias=False)
        delta_info['used'] = True
        delta_info['print_time'] = delta_meta.get('print_time', '')
        for st in delta_meta['stores']:
            if st not in stores_order:
                stores_order.append(st)

        added_order_keys = set()
        for r in delta_recs:
            okey = (r['store'], r['date'], r['order_id'])
            if okey not in base_order_keys:
                merged_recs.append(r)
                added_order_keys.add(okey)
                delta_info['added_rows'] += 1
        delta_info['added_orders'] = len(added_order_keys)

    # Run alias merging ("姓名" -> "姓名活動") across FULL merged dataset
    merged_aliases = []
    if merge_activity:
        all_raw_staffs = set(r['raw_staff'] for r in merged_recs)
        alias_map = {}
        for s in sorted(all_raw_staffs):
            if not s.endswith('活動') and (s + '活動') in all_raw_staffs:
                alias_map[s] = s + '活動'
        for orig, target in alias_map.items():
            matched = [r for r in merged_recs if r['raw_staff'] == orig]
            orders_set = sorted(set((r['store'][:4], r['date'], r['order_id']) for r in matched))
            amt = sum(r['sub'] for r in matched)
            merged_aliases.append((orig, target, amt, orders_set))
            for r in matched:
                r['staff'] = target

    # Discover all other sculpting/shapewear styles across merged dataset
    other_sculpt_styles = set()
    for r in merged_recs:
        st, nm = r['style'], r['name']
        if st in target_set:
            continue
        if st in core.KNOWN_OTHER_SCULPT_STYLES:
            other_sculpt_styles.add(st)
        elif nm not in core.EXCLUDE_OTHER_SCULPT_NAMES and (
            st.startswith('R80') or any(k in nm for k in ('束衣', '束褲', '塑褲', '塑衣', '連身束', '保健衣', '腰夾', '袖套', '腿套', '蝴蝶袖', '塑手臂'))
        ):
            other_sculpt_styles.add(st)

    latest_print = delta_info['print_time'] or base_meta.get('print_time', '')
    meta = {
        'company': base_meta['company'],
        'base_print_time': base_meta.get('print_time', ''),
        'latest_print_time': latest_print,
        'stores': stores_order,
        'merged_aliases': merged_aliases,
        'other_sculpt_styles': other_sculpt_styles,
        'delta_info': delta_info,
    }
    return merged_recs, meta


def build_view_payload(records, stores, target_codes, other_sculpt, target_amount_goal, label, meta, date_key=None):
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
                'name': ' / '.join(names) if names else '（無銷售）',
                'short_label': core.SKU_SHORT_LABEL.get(st, st).replace('\n', ' '),
                'qty': qty,
                'amount': amt,
                'sellers': sellers,
            })
        return out

    target_skus = build_sku_list(target_codes)
    other_present = [st for st in other_sculpt if sum(r['qty'] for r in records if r['style'] == st) != 0]
    other_sorted = sorted(other_present, key=lambda s: (-sum(r['qty'] for r in records if r['style'] == s), s))
    other_skus = build_sku_list(other_sorted)

    staff_list = []
    for idx, r in enumerate(all_sum['rows'], 1):
        staff_list.append({
            'rank': idx,
            'name': r['staff'],
            'sales': r['sales'],
            'net_orders': r['net_cnt'],
            'aov': r['aov'],
            'target_qty': r['t_tot'],
            'other_qty': r['o_tot'],
            'all_sculpt': r['all_sculpt'],
            'target_map': {tc: r['tc'][tc] for tc in all_sum['active_tc']},
        })

    ach_pct = round((all_sum['tot_sales'] / target_amount_goal) * 100, 1) if target_amount_goal > 0 else 0.0
    gap = all_sum['tot_sales'] - target_amount_goal

    # Notes for this view
    store_reconcile = ' ＋ '.join(f'{s["store"]} {s["sales"]:,} 元' for s in store_sums if s['sales'] != 0) or '尚無交易'
    notes = [f'{label}業績彙總：{store_reconcile} ＝ 合計 {all_sum["tot_sales"]:,} 元（共 {len(records):,} 筆明細）。']
    if meta['delta_info']['used']:
        di = meta['delta_info']
        notes.append(f'即時增量更新：已讀取 {di["file"]}，僅併入主檔未重複之新單共 {di["added_orders"]} 單（{di["added_rows"]} 筆明細）。')
    if meta['merged_aliases']:
        parts = []
        for orig, tgt, amt, olist in meta['merged_aliases']:
            if date_key is None or any(d == date_key for _, d, _ in olist):
                parts.append(f'「{orig}」併入「{tgt}」')
        if parts:
            notes.append('同人代號歸戶：' + '、'.join(parts) + '。')
    notes.append('款號精準比對：取 13 碼商品代號第 3–8 碼去除前導 0 比對，避免 R8020/R80201、R8023/R80231、R8051/R80511 重複計數。')
    if all_sum['shared_orders']:
        notes.append(f'多人共單（{len(all_sum["shared_orders"])} 筆）：業績依明細歸屬各人，「實單合計」列已扣除共單重複。')
    notes.append(f'有效單數（淨）＝ 正單 － 退單，排除 {all_sum["u_zero"]} 筆 0 元單（贈品補領、同價換貨、補銷備品）。')

    return {
        'label': label,
        'record_count': len(records),
        'summary': {
            'total_sales': all_sum['tot_sales'],
            'target_goal': target_amount_goal,
            'achievement_pct': ach_pct,
            'target_gap': gap,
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


def build_multiday_json(base_path, delta_path, target_codes, merge_activity=True):
    records, meta = load_and_merge_records(base_path, delta_path, target_codes, merge_activity=merge_activity)
    other_sculpt = meta['other_sculpt_styles']
    stores = meta['stores']

    # Group records by date
    by_date = defaultdict(list)
    for r in records:
        by_date[r['date']].append(r)

    # Ordered list of schedule dates (the 7 target dates + any extra dates in files)
    schedule_dates = list(DAILY_TARGETS)
    known_dates = {d['date'] for d in schedule_dates}
    for extra_d in sorted(by_date.keys()):
        if extra_d not in known_dates:
            schedule_dates.append({
                'date': extra_d,
                'short': extra_d[4:] if len(extra_d) >= 9 else extra_d,
                'weekday': '',
                'target': 0,
            })

    views = {}
    views['ALL'] = build_view_payload(
        records, stores, target_codes, other_sculpt,
        TOTAL_CAMPAIGN_TARGET, '全期累計 (12/08–12/14)', meta, date_key=None
    )

    schedule_out = []
    for dinfo in schedule_dates:
        dk = dinfo['date']
        drecs = by_date.get(dk, [])
        lbl = f'{dinfo["short"]} ({dinfo["weekday"]})' if dinfo['weekday'] else dinfo['short']
        v = build_view_payload(drecs, stores, target_codes, other_sculpt, dinfo['target'], lbl, meta, date_key=dk)
        views[dk] = v
        vs = v['summary']
        schedule_out.append({
            'date': dk,
            'short': dinfo['short'],
            'weekday': dinfo['weekday'],
            'target': dinfo['target'],
            'sales': vs['total_sales'],
            'achievement_pct': vs['achievement_pct'],
            'gap': vs['target_gap'],
            'unique_orders': vs['unique_orders'],
            'aov': vs['unique_aov'],
            'target_qty': vs['target_qty'],
            'all_sculpt': vs['all_sculpt'],
            'has_data': len(drecs) > 0,
        })

    active_dates = sorted(by_date.keys())
    date_span = f'{active_dates[0]}～{active_dates[-1]}' if active_dates else '115/12/08～115/12/14'

    return {
        'meta': {
            'company': meta['company'],
            'title': '活動業績目標、人員客單與雕塑件數即時看板',
            'date_span': date_span,
            'base_print_time': meta['base_print_time'],
            'print_time': meta['latest_print_time'],
            'generated_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'record_count': len(records),
            'stores': stores,
            'source_file': os.path.basename(base_path),
            'delta_info': meta['delta_info'],
            'total_campaign_target': TOTAL_CAMPAIGN_TARGET,
        },
        'schedule': schedule_out,
        'views': views,
    }


def main():
    parser = argparse.ArgumentParser(description='合併主檔與即時更新檔，產生多日分天 GitHub Pages 儀表板 data.json')
    parser.add_argument('--input', '-i', default=r'C:\Users\User\Pictures\明成\櫃別交易明細表.xlsx', help='歷史主檔 Excel（12/08–12/13）')
    parser.add_argument('--delta', '-u', default=r'C:\Users\User\Pictures\明成\櫃別交易明細表1.xlsx', help='即時更新檔 Excel（僅併入新單）')
    parser.add_argument('--site-dir', '-d', default=os.path.dirname(os.path.abspath(__file__)), help='網站專案目錄')
    parser.add_argument('--codes', '-c', default=','.join(core.DEFAULT_TARGET_CODES), help='指定雕塑款號清單')
    parser.add_argument('--push', action='store_true', help='更新後自動 git add / commit / push 到 GitHub')
    args = parser.parse_args()

    if not os.path.isfile(args.input):
        print(f'ERROR: 找不到主檔 Excel：{args.input}', file=sys.stderr)
        sys.exit(1)

    target_codes = [x.strip().upper() for x in args.codes.split(',') if x.strip()]
    payload = build_multiday_json(args.input, args.delta, target_codes)

    out_json = os.path.join(args.site_dir, 'data.json')
    with open(out_json, 'w', encoding='utf-8') as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)

    m = payload['meta']
    s = payload['views']['ALL']['summary']
    di = m['delta_info']
    print(f'UPDATED: {out_json}')
    print(f'SPAN={m["date_span"]} | PRINT={m["print_time"]} | TOTAL_SALES={s["total_sales"]:,} / {s["target_goal"]:,} ({s["achievement_pct"]}%) | ORDERS={s["unique_orders"]} | TARGET15={s["target_qty"]} | ALL_SCULPT={s["all_sculpt"]}')
    if di['used']:
        print(f'DELTA: {di["file"]} -> +{di["added_orders"]} new orders (+{di["added_rows"]} rows)')
    for d in payload['schedule']:
        st = f'{d["sales"]:>10,d} / {d["target"]:>9,d} ({d["achievement_pct"]:5.1f}%)' if d['has_data'] else f'{"(待更新)":>10s} / {d["target"]:>9,d}'
        print(f'  {d["short"]} ({d["weekday"]}): {st} | T15={d["target_qty"]:2d} | All={d["all_sculpt"]:2d}')

    if args.push:
        msg = f'Update multi-day sales data ({m["date_span"]} {m["print_time"] or datetime.now().strftime("%H:%M")})'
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
