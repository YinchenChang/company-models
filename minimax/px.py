"""現價與同業報價（data/inputs/px.csv；每週由 scripts/weekly_px.py 換成最新收盤）。

MiniMax 與港股同業智譜必須同一天收盤；對照用的 Anthropic（ANT，美股；不進基準）取同一次更新的最新收盤，休市日不同時最多容許相差 5 天，否則停下。可轉債以債務計的前提是現價低於轉換價 335 港元，不成立也停下（要改模型，不是換價）。
"""
import csv
import datetime as _dt
import os

HERE = os.path.dirname(os.path.abspath(__file__))
CONV = 335.0
_R = {r['symbol']: r for r in csv.DictReader(open(os.path.join(HERE, 'data', 'inputs', 'px.csv'), encoding='utf-8'))}
MM, ZP, ANT = (float(_R[s]['close']) for s in ('0100.HK', '2513.HK', 'ANT'))
D, D_ANT = _R['0100.HK']['date'], _R['ANT']['date']
assert _R['2513.HK']['date'] == D, 'MiniMax 與智譜的收盤日不同'
assert MM < CONV, f'現價 {MM} 已高於可轉債轉換價 {CONV}：可轉債不能再當債務，模型要改'
MM_T, ZP_T, CONV_X = f'{MM:.1f}', f'{ZP:.1f}', f'{CONV / MM:.1f}'

# 隨現價日走的兩個估值日期參數（v0.3 起自動算；以前停在 2026-11-05）
_day = _dt.date.fromisoformat(D)
assert abs((_dt.date.fromisoformat(D_ANT) - _day).days) <= 5, f'ANT 收盤日 {D_ANT} 與 MiniMax {D} 相差超過 5 天'
assert _day <= _dt.date(2027, 6, 30), '現價日已過 2027 年中：同業的 2027、2028 年共識要重取，評價日也要往前滾'
VAL_DATE = _dt.date(2026, 6, 30)
T_TGT = round((_day - VAL_DATE).days / 365 + 1, 6)                                    # 評價日到現價日，再加 12 個月
W26 = round(max(0, (_dt.date(2026, 12, 31) - _day).days) / 365, 6)                     # 未來 12 個月營收中 2026 年的權重
W29 = round(max(0, (_day - _dt.date(2026, 12, 31)).days) / 365, 6)                     # 目標時點（現價日＋12 個月）起算 12 個月中 2029 年的比例；2027 年的比例與 W26 相同
W26_DAYS = max(0, (_dt.date(2026, 12, 31) - _day).days)


def ant():
    """Anthropic 評價股數（十億股）與淨現金（十億美元），讀本專案 Anthropic 模型現行檔，不在這裡手寫。"""
    import glob
    from openpyxl import load_workbook
    f = glob.glob(os.path.join(HERE, '..', 'anthropic', 'dist', '*_Anthropic收支模型_v*.xlsx'))
    assert len(f) == 1, f'anthropic/dist 應只有一本活頁簿：{f}'
    ws = load_workbook(f[0], data_only=True, read_only=True)['Val']
    get = {str(r[0]).split('（')[0].split('＝')[0].strip(): r[2] for r in ws.iter_rows(max_row=90, max_col=3, values_only=True) if r[0]}
    return float(get['評價股數合計']), float(get['淨現金']), os.path.basename(f[0])
