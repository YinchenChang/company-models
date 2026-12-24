"""現價與同業報價（data/inputs/px.csv；每週由 scripts/weekly_px.py 換成最新收盤）。

MiniMax 與唯一同業智譜必須同一天收盤，否則停下。可轉債以債務計的前提是現價低於轉換價 335 港元，不成立也停下（要改模型，不是換價）。
"""
import csv
import os

HERE = os.path.dirname(os.path.abspath(__file__))
CONV = 335.0
_R = {r['symbol']: r for r in csv.DictReader(open(os.path.join(HERE, 'data', 'inputs', 'px.csv'), encoding='utf-8'))}
MM, ZP = float(_R['0100.HK']['close']), float(_R['2513.HK']['close'])
D = _R['0100.HK']['date']
assert _R['2513.HK']['date'] == D, 'MiniMax 與智譜的收盤日不同'
assert MM < CONV, f'現價 {MM} 已高於可轉債轉換價 {CONV}：可轉債不能再當債務，模型要改'
MM_T, ZP_T, CONV_X = f'{MM:.1f}', f'{ZP:.1f}', f'{CONV / MM:.1f}'
