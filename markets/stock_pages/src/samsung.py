"""三星電子個股閱讀頁 v1.0。用法：python3 samsung.py 輸出.html 清單.json"""
import sys
from memstock import build
R = [("倍數＝股價 ÷ 下一個會計年度末的共識每股淨值（個別來源見模型）。", "倍數＝股價 ÷ 約 2027 年底的共識每股淨值（個別來源見模型）。"),
     ("Siliconomics v0.23 已跟著下修", "Siliconomics 自 v0.23 起已跟著下修（現行 v0.26）"),
     ("合約價路徑是模型假設，沒有可對照的遠期市場價格；", "合約價路徑是模型假設，沒有可對照的遠期市場價格；上游供需表顯示 \u20602028 年以後 NAND 供給多於需求，基準價格卻只緩跌，這個矛盾還沒解決；")]
build("三星電子", "samsung/dist/*三星電子個股模型_v*.xlsx", "三星電子", "005930", sys.argv, repl=R)
