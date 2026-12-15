#!/usr/bin/env python3
"""
Update data.json actualRows + actuals from a new FY26 Excel file.

Usage:
    python3 scripts/update_data.py <path-to-excel>

Example:
    python3 scripts/update_data.py '/root/.claude/uploads/xxx/FY26______claude.xlsx'
"""

import json, re, sys, openpyxl
from datetime import datetime, timezone
from collections import defaultdict

import os
DATA_JSON = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'data.json')

BIZ_NAME_MAP = {'學習': '學習商品', '數位經典': '數位典藏'}
SKIP_BIZ = {'', '0', '事業', '事業別', '總計', '(空白)', '(全部)'}
MONTHS = ['4月','5月','6月','7月','8月','9月','10月','11月','12月','1月','2月','3月']

SHEET_RE      = re.compile(r'^(\d{2})(\d{2})\s*(WEB&KOL|EC|TM|經代銷)$')
SHEET_RE_DIGI = re.compile(r'^(\d{2})(\d{2})WEB數位典藏$')

# 數位典藏分頁沒有「製編」欄，只有「訂購方案」（01／12）。
# 使用者 2026-10-06 提供對應（出自 ERP 品號品名建置表 / 銷貨單品號主檔）：
#   方案 01（月繳 499）  → 20250WJ01 數位典藏1個月
#   方案 12（年繳 4,788）→ 20250WJ12 數位典藏1年
# 有了製編，TOP20／SKU 等以製編彙總的分頁才看得到數位典藏，
# 也才能拆「月繳 vs 年繳」。出現未知方案時會印出警告，不可默默吃掉。
DIGI_PLAN_CODES = {
    '01': ('20250WJ01', '數位典藏1個月'),
    '12': ('20250WJ12', '數位典藏1年'),
    '03': ('20250WJ03', '數位典藏3個月'),   # 品號主檔 2026-11-30 新增的方案
}

# 事業別指定（使用者 2026-12-02 確認）：這些製編不在品號主檔，明細檔會預設成學習周邊。
# 套用在所有列上，包括凍結月份沿用 data.json 的列。主檔收錄後仍以這裡為準，確認一致再移除。
BIZ_OVERRIDES = {
    '20260FXAC': '學習商品',   # 好情緒EQ X品格套組+顏色娃娃扮演組
    '20250FE01': '學習商品',   # 點讀巧虎
    '20250FD02': '學習商品',   # 巧虎100感應智慧星
    '20250FE05': '學習商品',   # 雙語圖鑑-4
    '20250FA13': '學習商品',   # 活用手冊
    '20250FD01': '生活周邊',   # 巧虎收納袋
    '20210PM03': '生活周邊',   # 巧虎隔尿裙
}


# ── 逐筆排除清單（測試單等確認過的錯誤資料）────────────────────────
# 條件寫到「日期＋通路＋製編＋數量＋金額」五項全中才排除，避免誤殺真實交易。
# 每一筆都要寫明是誰、哪一天確認的；沒有確認就不要往這裡加。
EXCLUDED_ROWS = [
    {
        'reason': '測試單（使用者 2026-10-06 向資訊部門確認）',
        'date': '2026-04-07', 'ch': 'WEB', 'code': '20250WJ12',
        'qty': 1, 'amt': 10.0,   # 年繳正常未稅單價 4,560，此筆為 10 元
    },
]


def excluded_row(rec):
    """回傳符合的排除規則；不符則 None。五個欄位全中才算。"""
    for e in EXCLUDED_ROWS:
        if (rec.get('date') == e['date'] and rec.get('ch') == e['ch']
                and (rec.get('code') or '') == e['code']
                and abs((rec.get('qty') or 0) - e['qty']) < 1e-6
                and abs(rec.get('amt', 0) - e['amt']) < 0.01):
            return e
    return None


def digi_plan(v):
    """訂購方案 → (製編, 品名)；未知方案回 (None, None)。

    來源可能是數字 1／12 或字串 '01'／'12'，一律正規化為兩位數字串。
    """
    if v is None:
        return None, None
    sv = str(v).strip()
    if sv.endswith('.0'):
        sv = sv[:-2]
    sv = sv.zfill(2)
    return DIGI_PLAN_CODES.get(sv, (None, None))

SHEET_CONFIG = {
    'WEB&KOL': {'header_row':2, 'biz':0,'code':1,'date':2,'channel':3,'qty':4,'amt':5,
                'channel_map':{'網站':'WEB','團購':'KOL'}},
    'EC':      {'header_row':2, 'biz':0,'code':1,'date':2,'qty':3,'amt':4, 'fixed':'EC'},
    'TM':      {'header_row':2, 'biz':0,'code':1,'date':2,'qty':4,'amt':6, 'fixed':'TM'},
    '經代銷':   {'header_row':2, 'biz':0,'code':1,'date':2,'qty':4,'amt':5, 'fixed':'經代銷'},
}

# 國定假日表：欄位 [年度, 日期, 假日名稱, 星期]
HOLIDAY_SHEET = '國定假日表'
FY26_START = '2026-04-01'
FY26_END   = '2027-03-31'
WEEKDAY_CH = ['一', '二', '三', '四', '五', '六', '日']  # Mon..Sun

# 停班停課（颱風假等，非國定假日；手動維護，每次更新自動併入）
# refs：各日期各自對應之佐證新聞連結，供事後查證停班停課正確性（一日一則）
# nonWorking=True：這天不算工作天（併入 data.json 的 holidays；平日要另外在 WORKING_DAYS_OVERRIDE 扣掉）。
# 2026-10-27 使用者指示：颱風停班停課要更正上班天數，7 月巴威颱風也一併追溯扣除。
EXTRA_SUSPENSIONS = [
    {'date': '2026-07-10', 'name': '巴威颱風・台北市停班停課', 'category': '停班停課', 'nonWorking': True,
     'refs': ['https://news.pts.org.tw/article/816893']},
    {'date': '2026-07-11', 'name': '巴威颱風・台北市停班停課', 'category': '停班停課', 'nonWorking': True,
     'refs': ['https://news.pts.org.tw/article/817086']},
    {'date': '2026-10-23', 'name': '薔琵颱風・台北市停班停課', 'category': '停班停課', 'nonWorking': True,
     'refs': ['https://tw.news.yahoo.com/10-23%E5%8F%B0%E5%8C%97%E5%B8%82%E6%94%BE%E9%A2%B1%E9%A2%A8%E5%81%87-%E8%96%94%E7%90%B5%E9%A2%B1%E9%A2%A8%E4%BE%86%E8%A5%B2-%E5%85%A8%E5%8F%B0%E6%9C%80%E6%96%B0%E5%81%9C%E7%8F%AD%E5%81%9C%E8%AA%B2%E5%90%8D%E5%96%AE-%E6%AC%A1%E7%9C%8B-141340998.html']},
    {'date': '2026-10-24', 'name': '薔琵颱風・台北市停班停課', 'category': '停班停課', 'nonWorking': True,
     'refs': ['https://www.cw.com.tw/article/5143370']},
]

# 工作天數的人工更正（data.json 的 workingDays 是 2026-05 依 Excel「年度工作天」上傳的固定值，每日更新不會重算）。
# 停班停課落在平日時，在這裡寫入更正後的天數；每次更新都會套用（重複執行結果相同）。
WORKING_DAYS_OVERRIDE = {
    '2026/07': 22,   # 原 23 天，扣 7/10（五）巴威颱風停班停課（2026-10-27 追溯）
    '2026/10': 19,   # 原 20 天，扣 10/23（五）薔琵颱風停班停課
}

# ══════════════════════════════════════════════════════════════════
# 預購（尚未出貨）→ 不計入實績
# ------------------------------------------------------------------
# 商品停售後開放預購，但要等入庫才出貨。來源 Excel 會把預購單掛在
# 「訂單日」，若直接計入實績等於把尚未發生的收入提前認列。
# 這裡在解析階段就把符合規則的列分流到 preorderRows，
# 不進 actualRows / actuals，但完整保留供「預購狀況」分頁追蹤。
#
# ⚠ 出貨後的認列：來源 Excel **不會**以出貨日重新開列（已向業務端確認），
#   訂單列會一直掛在訂單日。因此出貨完成後必須手動把
#   `recognizeMonth` 設為認列月份（例：'11月' 或 '12月'），
#   屆時這些列會改以該月計入實績。在那之前維持 None＝不認列。
PREORDER_RULES = [
    {
        'id': 'dianduo-tujian',
        'title': '巧虎雙語點讀圖鑑',
        'codes': ['20250FE00', '20250FXBH', '20250FE03'],
        # ⚠ 通路很重要：各通路把訂單寫進每日 Excel 的「時點」不同。
        #   EC / WEB / KOL：以「訂單日」開列 —— 尚未出貨就會出現在每日明細，
        #                   故訂單日落在預購期內者＝預購，必須排除。
        #   TM           ：以「發貨日」開列 —— 預購單在「未發送」狀態下
        #                   根本不會進到每日明細（已於 2026-10-01 核對確認：
        #                   預購檔有 TM 9/29 4 套，actualRows 中 9/22 之後 0 列）。
        #                   因此 TM 一旦出現在每日明細就代表「已出貨」＝真實營收，
        #                   **絕對不能排除**。納入 TM 會把已出貨的營收誤殺。
        'channels': ['WEB', 'KOL', 'EC', '經代銷'],
        # 分冊（20250FE03，381 元／件）另外開一組通路：使用者 2026-10-02 指示
        # 比照排除，而它唯一一列就是 TM 9/30。分冊單價低、數量零星，
        # 11 月誤殺的金額風險極小，故只對這個製編放行 TM；
        # 套組（FE00／FXBH）的 TM 保護維持不變。
        'channelsByCode': {'20250FE03': ['WEB', 'KOL', 'EC', '經代銷', 'TM']},
        # 已人工確認過、同意排除的 TM 列截止日。晚於這天的 TM 列會觸發警報，
        # 因為 TM 出現在每日明細＝已出貨，代表入庫出貨已經開始。
        'tmAcknowledgedThrough': '2026-09-30',
        'start': '2026-09-29',
        'end':   '2026-11-12',       # 業連 737738753：原 11/26，提前截止
        'recognizeMonth': '11月',        # 2026-11-17 打開：11/16 出貨（使用者 2026-11-05 決定認列在 11 月）
        # 認列後這些列的 date 改成出貨日（原訂單日留在 orderDate）。
        # 使用者 2026-11-09 決定：11/16 出貨，11/16 的資料進來時打開，全部算在 11/16。
        'recognizeDate': '2026-11-16',
        'timeline': [
            {'date': '2026-09-21', 'label': '陸續於各管道停售'},
            {'date': '2026-09-29', 'label': '開始預購'},
            {'date': '2026-11-12', 'label': '預購結束'},
            {'date': '2026-11-18', 'label': '重新上架'},
        ],
        'note': '「巧虎雙語點讀圖鑑」9/21 陸續於各管道停售，9/29(二)–11/12(四) 進行預購，'
                '11/13(五)–11/17(二) 停售，11/16(一) 起預購單出貨，11/18(三) 重新上架。預購金額未出貨前不計入實績。'
                '分冊（20250FE03）亦比照辦理。',
    },
]


def preorder_match(code, date_str, channel=None):
    """回傳符合的預購規則；不符則 None。

    規則若有指定 channels，只有該些通路才算預購（見 PREORDER_RULES 內註解：
    以發貨日開列的通路，進到每日明細時已出貨，不可排除）。
    """
    if not code or not date_str:
        return None
    for rule in PREORDER_RULES:
        if code not in rule['codes']:
            continue
        if not (rule['start'] <= date_str <= rule['end']):
            continue
        chs = (rule.get('channelsByCode') or {}).get(code) or rule.get('channels')
        if chs and channel not in chs:
            continue
        return rule
    return None


def normalize_biz(name):
    t = str(name).strip()
    return BIZ_NAME_MAP.get(t, t)

def num(v):
    if v is None or v == '': return 0.0
    try: return float(v)
    except: return 0.0

def parse_date(v):
    if v is None: return None
    if isinstance(v, datetime): return v.strftime('%Y-%m-%d')
    s = str(v).strip()
    for fmt in ('%Y/%m/%d', '%Y-%m-%d', '%m/%d/%Y'):
        try: return datetime.strptime(s, fmt).strftime('%Y-%m-%d')
        except: pass
    return None

def build_holiday_info(wb):
    """國定假日表（FY26 期間）＋停班停課 → [{date, weekday, name, category}] 昇順。"""
    items = {}
    if HOLIDAY_SHEET in wb.sheetnames:
        for row in list(wb[HOLIDAY_SHEET].iter_rows(values_only=True))[1:]:
            if not row or not isinstance(row[1], datetime): continue
            iso = row[1].strftime('%Y-%m-%d')
            if iso < FY26_START or iso > FY26_END: continue
            name = str(row[2]).strip() if row[2] else ''
            items[iso] = {'date': iso, 'weekday': WEEKDAY_CH[row[1].weekday()],
                          'name': name, 'category': '國定假日'}
    for e in EXTRA_SUSPENSIONS:
        d = datetime.strptime(e['date'], '%Y-%m-%d')
        items[e['date']] = {'date': e['date'], 'weekday': WEEKDAY_CH[d.weekday()],
                            'name': e['name'], 'category': e['category'],
                            'refs': e.get('refs', [])} | ({'nonWorking': True} if e.get('nonWorking') else {})
    return [items[k] for k in sorted(items)]

# 明確凍結的月份：主檔的這些月份分頁一律不讀，沿用 data.json（2026-12-02：11 月樞紐重建後版面不同，她要最快的做法）
FROZEN_MONTHS = {'11月'}


def main(excel_path):
    print(f'Loading {excel_path} …')
    wb = openpyxl.load_workbook(excel_path, data_only=True, read_only=True)
    actual_rows = []
    preorder_rows = []      # 預購（未出貨）→ 不計入實績
    digi_unknown = {}       # 數位典藏：未知的訂購方案 → 筆數（要讓它浮出來，不可默默吃掉）
    excluded_hits = []      # 命中 EXCLUDED_ROWS 的列（測試單等）

    for sheet_name in wb.sheetnames:
        sname = sheet_name.strip()
        mfz = re.match(r'^\d{2}(\d{2})', sname)
        if mfz and f'{int(mfz.group(1))}月' in FROZEN_MONTHS and (SHEET_RE_DIGI.match(sname) or SHEET_RE.match(sname)):
            print(f'  {sheet_name}: 略過（{int(mfz.group(1))}月已凍結，沿用 data.json）')
            continue

        # --- WEB數位典藏 sheets: <YYMM>WEB數位典藏 ---
        md = SHEET_RE_DIGI.match(sname)
        if md:
            mm = md.group(2)
            month_label = f'{int(mm)}月'
            ws = wb[sheet_name]
            all_rows = list(ws.iter_rows(values_only=True))
            # 佔位（假）資料判定：整張分頁無任何有效日期 → 略過
            if not any(parse_date(r[1]) for r in all_rows[1:] if r and len(r) > 1):
                print(f'  {sheet_name}: 略過（無有效日期，判定為佔位假資料）')
                continue
            kept = skip_zero = 0
            # cols: 0=seq, 1=date, 2=起訂年月, 3=管道代碼, 4=方案, 5=單價, 6=qty, 7=訂購金額, 8=銷售額(amt), 9=稅
            for row in all_rows[1:]:
                if not row: continue
                amt = num(row[8])
                if amt == 0: skip_zero += 1; continue
                qty = num(row[6])
                plan = row[4] if len(row) > 4 else None
                code, cname = digi_plan(plan)
                if code is None:
                    digi_unknown[str(plan).strip()] = digi_unknown.get(str(plan).strip(), 0) + 1
                rec = {
                    'month': month_label, 'biz': '數位典藏', 'ch': 'WEB',
                    'code': code or '', 'name': cname or '',
                    'qty': qty, 'amt': round(amt, 2),
                    'date': parse_date(row[1]),
                }
                ex = excluded_row(rec)
                if ex:
                    excluded_hits.append((rec, ex)); continue
                actual_rows.append(rec)
                kept += 1
            print(f'  {sheet_name}: {kept} rows kept, {skip_zero} zero-amt skipped')
            continue

        # --- Standard sheets: WEB&KOL / EC / TM ---
        m = SHEET_RE.match(sname)
        if not m: continue
        yy, mm, suffix = m.group(1), m.group(2), m.group(3)
        month_label = f'{int(mm)}月'
        cfg = SHEET_CONFIG[suffix]
        ws = wb[sheet_name]
        all_rows = list(ws.iter_rows(values_only=True))
        # 佔位（假）資料判定：整張分頁無任何有效日期 → 略過
        dcol = cfg['date']
        if not any(parse_date(r[dcol]) for r in all_rows[cfg['header_row']+1:] if r and len(r) > dcol):
            print(f'  {sheet_name}: 略過（無有效日期，判定為佔位假資料）')
            continue
        kept = skip_zero = 0

        for row in all_rows[cfg['header_row']+1:]:
            if not row: continue
            raw_biz = row[cfg['biz']]
            raw_trim = '' if raw_biz is None else str(raw_biz).strip()
            if raw_trim in SKIP_BIZ: continue
            biz = normalize_biz(raw_trim)

            qty = num(row[cfg['qty']])
            amt = num(row[cfg['amt']])
            if amt == 0: skip_zero += 1; continue

            if 'channel_map' in cfg:
                ch_raw = row[cfg['channel']]
                ch_key = '' if ch_raw is None else str(ch_raw).strip()
                channel = cfg['channel_map'].get(ch_key)
                if not channel: continue
            else:
                channel = cfg['fixed']

            code = '' if row[cfg['code']] is None else str(row[cfg['code']]).strip()
            dstr = parse_date(row[cfg['date']])
            rec = {
                'month': month_label, 'biz': biz, 'ch': channel,
                'code': code, 'name': '',
                'qty': qty, 'amt': round(amt, 2),
                'date': dstr,
            }
            rule = preorder_match(code, dstr, channel)
            if rule and not rule.get('recognizeMonth'):
                rec['preorderId'] = rule['id']
                preorder_rows.append(rec)          # 預購未出貨 → 不進實績
                continue
            if rule and rule.get('recognizeMonth'):
                rec['preorderId'] = rule['id']     # 已出貨 → 改以認列月、認列日計入實績
                rec['orderMonth'] = rec['month']   # 原本的訂單月、訂單日留著，預購分頁仍用它們
                rec['orderDate'] = rec['date']
                rec['month'] = rule['recognizeMonth']
                rec['date'] = rule.get('recognizeDate') or rec['date']
            actual_rows.append(rec)
            kept += 1

        print(f'  {sheet_name}: {kept} rows kept, {skip_zero} zero-amt skipped')

    # 當天（含）以後的列先不收（2026-12-15）：數位典藏分頁會有當天上午的訂單，
    # 收進來會讓最後日期跳到今天，推估把今天當成 0 業績的工作日。隔天再進。
    today = datetime.now().date().isoformat()
    future = [r for r in actual_rows if r.get('date') and r['date'] >= today and not r.get('preorderId')]
    if future:
        actual_rows = [r for r in actual_rows if not (r.get('date') and r['date'] >= today and not r.get('preorderId'))]
        print(f'  當天以後的列先不收：{len(future)} 列、{sum(r["amt"] for r in future):,.0f} 元'
              f'（{", ".join(sorted({r["date"] + " " + r["biz"] for r in future}))}）')

    # 已結束月份的凍結（2026-12-02 使用者決定）：她可以刪掉結束月份的樞紐或分頁。
    # 某個「當月以前」的月份＋分頁種類在主檔讀不到任何列時，沿用 data.json 既有的列。
    # 還有樞紐的月份照常重讀（月初的取消單仍會反映）；當月讀不到時不凍結，由 check_source 擋下。
    def src_kind(r):
        if r.get('biz') == '數位典藏' and r.get('date'):
            return 'DIGI'
        return {'WEB': 'WEB&KOL', 'KOL': 'WEB&KOL'}.get(r['ch'], r['ch'])
    src_month = lambda r: r.get('orderMonth') or r['month']
    real_dates = [r['date'] for r in actual_rows if r.get('date') and not r.get('preorderId')]
    if real_dates:
        cur_month = f'{int(max(real_dates)[5:7])}月'
        try:
            with open(DATA_JSON, encoding='utf-8') as f:
                prev_data = json.load(f)
        except (OSError, ValueError):
            prev_data = {}
        parsed = {(src_month(r), src_kind(r)) for r in actual_rows + preorder_rows}
        carry = defaultdict(list)
        for r in prev_data.get('actualRows', []):
            key = (src_month(r), src_kind(r))
            if key[0] in MONTHS and MONTHS.index(key[0]) < MONTHS.index(cur_month) and key not in parsed:
                carry[key].append(r)
        for (m, k), rows in sorted(carry.items(), key=lambda x: (MONTHS.index(x[0][0]), x[0][1])):
            actual_rows.extend(rows)
            print(f'  凍結：{m} {k}（主檔已無資料，沿用 data.json {len(rows)} 列、'
                  f'{sum(r["amt"] for r in rows):,.0f} 元）')

    # 認列日的資料還沒進來就先不認列：否則實績最後日期會跳到認列日，
    # 前日、時間進度、檔期狀態都會以為那天已經過了。
    last_real = max((r['date'] for r in actual_rows if r.get('date') and not r.get('preorderId')), default='')
    for rule in PREORDER_RULES:
        rd = rule.get('recognizeDate')
        if not rule.get('recognizeMonth') or (rd and last_real >= rd):
            continue
        back = [r for r in actual_rows if r.get('preorderId') == rule['id']]
        if not back:
            continue
        actual_rows = [r for r in actual_rows if r.get('preorderId') != rule['id']]
        for r in back:
            r['month'] = r.pop('orderMonth')
            r['date'] = r.pop('orderDate')
            preorder_rows.append(r)
        print()
        print('  ' + '!' * 68)
        print(f'  !! 規則「{rule["id"]}」已設 recognizeMonth，但資料只到 {last_real}，'
              f'還沒到認列日 {rd}：{len(back)} 列先不認列')
        print('  ' + '!' * 68)

    print(f'Total: {len(actual_rows)} actualRows')
    if excluded_hits:
        print()
        print(f'逐筆排除（不計入實績）：{len(excluded_hits)} 筆')
        for rec, e in excluded_hits:
            print(f"  {rec['date']}  {rec['ch']:4s} {rec['code']}  "
                  f"{rec['qty']:.0f} 件 {rec['amt']:,.0f} 元　← {e['reason']}")
    missed = [e for e in EXCLUDED_ROWS if not any(h[1] is e for h in excluded_hits)]
    if missed:
        print()
        print('  ' + '!' * 68)
        print(f'  !! EXCLUDED_ROWS 有 {len(missed)} 筆規則沒有命中任何資料：')
        for e in missed:
            print(f"  !!   {e['date']} {e['ch']} {e['code']} {e['qty']}件 {e['amt']}元 —— {e['reason']}")
        print('  !! 來源檔可能已自行修正，確認後請把該規則從 EXCLUDED_ROWS 移除。')
        print('  ' + '!' * 68)

    if digi_unknown:
        print()
        print('  ' + '!' * 68)
        print(f'  !! 數位典藏出現未知的「訂購方案」：{digi_unknown}')
        print('  !! 這些列的製編會是空的，TOP20／SKU 分頁看不到。')
        print('  !! 請在 scripts/update_data.py 的 DIGI_PLAN_CODES 補上對應製編。')
        print('  ' + '!' * 68)

    if preorder_rows:
        pq = sum(r['qty'] for r in preorder_rows)
        pa = sum(r['amt'] for r in preorder_rows)
        print(f'預購（不計入實績）: {len(preorder_rows)} 列 / {pq:.0f} 件 / {pa:,.0f} 元'
              f'  最後日期 {max(r["date"] for r in preorder_rows)}')
        # ⚠ 出貨開始的早期警報：TM 以發貨日開列，TM 列一旦被排除就代表
        #   「已經出貨的營收被擋掉了」。套組（FE00／FXBH）的 TM 不在規則內，
        #   所以這裡只會抓到分冊；但若未來放寬，這道警報就是最後一關。
        #   看到它＝該去把對應規則的 recognizeMonth 設成出貨月份。
        for rule in PREORDER_RULES:
            if rule.get('recognizeMonth'):
                continue
            ack = rule.get('tmAcknowledgedThrough') or ''
            tm = [r for r in preorder_rows
                  if r.get('preorderId') == rule['id'] and r['ch'] == 'TM'
                  and r['date'] > ack]
            if tm:
                print()
                print('  ' + '!' * 68)
                print(f'  !! 規則「{rule["id"]}」排除了 {len(tm)} 列**新的** TM 資料'
                      f'（{sum(r["qty"] for r in tm):.0f} 件 / {sum(r["amt"] for r in tm):,.0f} 元）')
                print('  !! TM 以發貨日開列 ——「出現在每日明細」＝「已經出貨」。')
                print('  !! 若這些是已出貨的營收，請立刻把該規則的 recognizeMonth')
                print(f'  !! 設為出貨月份（目前 None），否則這筆營收會被永久少算。')
                print('  !! 最後日期：' + max(r['date'] for r in tm))
                print('  ' + '!' * 68)
        # 認列日的資料已經進來，認列卻還沒打開：提醒確認出貨後設定 recognizeMonth
        for rule in PREORDER_RULES:
            rd = rule.get('recognizeDate')
            if rule.get('recognizeMonth') or not rd or last_real < rd:
                continue
            n = sum(1 for r in preorder_rows if r.get('preorderId') == rule['id'])
            if n:
                print()
                print('  ' + '!' * 68)
                print(f'  !! 規則「{rule["id"]}」的認列日 {rd} 已有資料（最後 {last_real}），'
                      f'仍有 {n} 列預購未認列')
                print('  !! 確認已出貨後，把 recognizeMonth 設為認列月份再重跑')
                print('  ' + '!' * 68)

    moved = defaultdict(float)
    for r in actual_rows + preorder_rows:
        b = BIZ_OVERRIDES.get(r.get('code') or '')
        if b and r['biz'] != b:
            moved[(r['code'], r['biz'], b)] += r['amt']
            r['biz'] = b
    for (c, b0, b1), a in sorted(moved.items()):
        print(f'  事業別指定：{c} {b0} → {b1}（{a:,.0f} 元）')

    # Build actuals aggregate
    actuals = {m: {'amount': defaultdict(lambda: defaultdict(float)),
                   'qty':    defaultdict(lambda: defaultdict(float))} for m in MONTHS}
    for r in actual_rows:
        if r['month'] not in actuals: continue
        actuals[r['month']]['amount'][r['biz']][r['ch']] += r['amt']
        actuals[r['month']]['qty'][r['biz']][r['ch']] += r['qty']
    actuals_plain = {
        m: {
            'amount': {b: dict(ch) for b, ch in actuals[m]['amount'].items()},
            'qty':    {b: dict(ch) for b, ch in actuals[m]['qty'].items()},
        } for m in MONTHS
    }

    # Print month summary
    for m in MONTHS:
        if actuals_plain[m]['amount']:
            totals = {b: round(sum(v.values())/10000) for b, v in actuals_plain[m]['amount'].items()}
            print(f'  {m}: {totals} 萬')

    # Update data.json
    with open(DATA_JSON) as f:
        data = json.load(f)
    data['actualRows'] = actual_rows
    data['actuals'] = actuals_plain
    data['preorderRows'] = preorder_rows
    data['preorderRules'] = [
        {k: v for k, v in rule.items() if k != 'codes'} | {'codes': rule['codes']}
        for rule in PREORDER_RULES
    ]
    holiday_info = build_holiday_info(wb)
    data['holidayInfo'] = holiday_info
    print(f'holidayInfo: {len(holiday_info)} 筆（含 {len(EXTRA_SUSPENSIONS)} 停班停課）')
    # 不算工作天的停班停課 → 併入 holidays（時間進度、預估目標、每平日等全站計算都讀這份）
    nonworking = {e['date'] for e in EXTRA_SUSPENSIONS if e.get('nonWorking')}
    if nonworking:
        data['holidays'] = sorted(set(data.get('holidays') or []) | nonworking)
    for ym, n in WORKING_DAYS_OVERRIDE.items():
        data.setdefault('workingDays', {})[ym] = n
    if nonworking or WORKING_DAYS_OVERRIDE:
        print(f'停班停課不算工作天：{sorted(nonworking)}；工作天更正：{WORKING_DAYS_OVERRIDE}')
    data['generatedAt'] = datetime.now(timezone.utc).isoformat()
    with open(DATA_JSON, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, separators=(',', ':'))
    print(f'data.json updated ({len(json.dumps(data, ensure_ascii=False))//1024} KB)')

if __name__ == '__main__':
    if len(sys.argv) < 2:
        print('Usage: python3 scripts/update_data.py <excel-path>')
        sys.exit(1)
    main(sys.argv[1])
