"""SK 海力士個股閱讀頁 v1.0。用法：python3 skhynix.py 輸出.html 清單.json"""
import sys
from memstock import build
from hwfam import *
R = [("倍數＝股價 ÷ 下一個會計年度末的共識每股淨值（個別來源見模型）。", "倍數＝股價 ÷ 約 2027 年底的共識每股淨值（個別來源見模型）。"),
     ("Siliconomics v0.23 已跟著下修", "Siliconomics 自 v0.23 起已跟著下修（現行 v0.26）"),
     ("合約價路徑是模型假設，沒有可對照的遠期市場價格；", "合約價路徑是模型假設，沒有可對照的遠期市場價格；上游供需表顯示 \u20602028 年以後 NAND 供給多於需求，基準價格卻只緩跌，這個矛盾還沒解決；")]


def hook(m, k):
    """頁首第一句：強力買進貼著買進的界線時先講。"""
    c = [r for a, v, r in m.flips if r != m.rate]
    x = m.dn_b[1] / m.tp if m.dn_b else 0
    if m.rate != "強力買進" or x < 0.95:
        return {}
    judge(all(r in ("買進", "中立") for r in c), "海力士頁首「換讀法大多只降到買進」：有讀法變成" + "、".join(sorted(set(c))))
    return {"edge": f"<b>看多的方向比級別可靠：強力買進與買進都站得住。</b>目標價只要再低 {pct(1 - x, 1)} 就降為買進；測過的讀法裡有好幾種會降到買進（見圖 1b）。"}


build("SK 海力士", "skhynix/dist/*SK海力士個股模型_v*.xlsx", "SK 海力士", "000660", sys.argv, repl=R, hook=hook)
