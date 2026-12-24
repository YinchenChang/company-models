# 勝宏敏感度快照（v0.5 起；樣板 kinsus/sens_kinsus.py）：每個案例以環境變數 VG_OVERRIDE 覆寫 In 頁輸入後整本重建、
# 重算，讀加權目標價與 DCF 目標價，寫入 victory_giant/sens.json；正式建置（build_victory_giant.py → v05_post.py）寫入 Sens 頁「加權目標價相對基準」表。
# In 頁或模型改動後重跑一次，再正式建置。用法：python3 victory_giant/sens_victory_giant.py [暫存資料夾]
import glob, json, os, shutil, subprocess, sys
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
TMP = sys.argv[1] if len(sys.argv) > 1 else "/tmp/victory_giant_x/sens"
BUILD = os.path.join(HERE, "build_victory_giant.py")
env0 = {k: v for k, v in os.environ.items() if k not in ("VG_OVERRIDE", "SIL_COORD_ALT", "COORD_RUN")}
_M = lambda pre, s, ys=(27, 28, 29): ";".join(f"{pre}_{y}={s}" for y in ys)
_I = lambda s: ";".join(_M(p, s) for p in ("cmpx", "swx", "midx"))
# (代號, 白話標籤, 低案覆寫, 高案覆寫, 設定說明)；@lo／@hi＝In 頁敏感度低／高欄
CASES = [
    ("idx", "每 GW 電路板金額成長（低／高）", _I("@lo"), _I("@hi"), "運算板、交換器板、中板三項世代指數 2027–2029 同取低值或高值（依據最弱的假設）"),
    ("mid", "只動中板與背板的每 GW 金額成長（低／高）", _M("midx", "@lo"), _M("midx", "@hi"), "2027 1.40／2.60、2028 1.80／4.00、2029 2.00／5.00（基準 2.00／3.00／3.50）"),
    ("rel", "勝宏在 AI 電路板的份額（流失／守住）", _M("rel", "@lo"), _M("rel", "@hi"), "相對 2026 年：低 0.70／0.60／0.55、高 1.00／1.00／0.95（基準 0.90／0.80／0.75）"),
    ("mf", "AI 部署規模（少兩成／多兩成）", "mf=@lo", "mf=@hi", "2027 年起三情境同乘 0.8 或 1.2"),
    ("pp", "同規格電路板價格（回落快／持穩）", _M("pp", "@lo"), _M("pp", "@hi"), "低 0.95／0.90／0.85、高 1.03／1.02／1.00（基準 1.00／0.97／0.94）"),
    ("cx", "產能開出速度（較慢／較快；擴產支出跟著變）", _M("cx", "@lo"), _M("cx", "@hi"), "產能指數低 1.45／1.95／2.40、高 1.90／2.80／3.40（基準 1.70／2.40／3.00）"),
    ("cx_k", "每增加 1 元年產能要花的錢（0.55／0.86 元）", "cx_k=@lo", "cx_k=@hi", "基準約 0.74 元，由公司 2025、2026 年實際支出反推"),
    ("cx_q4", "2026 年第四季資本支出（30 億／62.8 億）", "cx_q4=@lo", "cx_q4=@hi", "基準 39.1 億元；高值＝2026 年用滿公司 180 億元上限"),
    ("cx_x28", "基準與保守情境 2028 年停建（只做維持）", "cx_x28=@lo", None, "2028 年產能用不滿時停止擴產"),
    ("cx_fix", "資本支出改用近三年平均占營收比例（約 33%）", "cx_fix=1", None, "2027–2029 年不看產能，一律占營收 33%"),
    ("dep", "新廠折舊多吃掉營收 3 個百分點", "opx_adj=0.03", None, "2027 年起營業利益率少 3 個百分點；模型沒有另建折舊，本列示範新廠折舊沒被毛利率涵蓋時的影響（現金流沒有加回，略偏保守）"),
    ("gmu", "AI 電路板毛利率額外改善（沒有改善／較多）", _M("gmu", "@lo"), _M("gmu", "@hi"), "低每年 -1 個百分點、高 +3／+4／+5 個百分點（基準 +1／+2／+3）"),
    ("q4g", "2026 年第四季營收季增（10%／40%）", "q4g=@lo", "q4g=@hi", "基準季增 25%"),
    ("q_opx", "2026 年第四季營業費用率（7.3%／8.7%）", "q_opx=@lo", "q_opx=@hi", "基準 8.0%"),
    ("phi", "營業費用跟著營收成長的程度（0.4／1.0）", "phi=@lo", "phi=@hi", "基準 0.6"),
]


def lab(ws, prefix):
    return next(r for r in range(1, ws.max_row + 1) if isinstance(ws.cell(r, 1).value, str) and ws.cell(r, 1).value.strip().startswith(prefix))


def run(jobs, sub):
    raw, rc = os.path.join(TMP, sub, "raw"), os.path.join(TMP, sub, "rc")
    shutil.rmtree(os.path.join(TMP, sub), ignore_errors=True); os.makedirs(raw); os.makedirs(rc)
    for nm, ov in jobs.items():
        subprocess.run([sys.executable, BUILD, os.path.join(raw, f"{nm}.xlsx")], check=True, env={**env0, "VG_OVERRIDE": ov}, stdout=subprocess.DEVNULL)
    subprocess.run(["soffice", "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", rc] + sorted(glob.glob(os.path.join(raw, "*.xlsx"))),
                   check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    return rc


def read(rc, nm):
    V = openpyxl.load_workbook(os.path.join(rc, f"{nm}.xlsx"), data_only=True)["Val"]
    return dict(tp=V.cell(lab(V, "目標價（DCF 與 Comparable 加權）"), 2).value, dcf=V.cell(lab(V, "DCF 目標價（情境加權）"), 2).value)


if __name__ == "__main__":
    b = read(run({"base": ""}, "base"), "base")
    JOBS = {f"{k}__{sd}": ov for k, _, lo, hi, _ in CASES for sd, ov in (("lo", lo), ("hi", hi)) if ov}
    rc = run(JOBS, "cases"); biz = {}
    for nm in JOBS:
        k, side = nm.split("__"); r = read(rc, nm)
        biz.setdefault(k, {})["低" if side == "lo" else "高"] = r
        print(f"{nm:12s} 加權 {r['tp']:.2f}（{r['tp'] / b['tp'] - 1:+.2%}）DCF {r['dcf']:.2f}")
    json.dump({"_base": b, "cases": [{"key": k, "label": l, "setting": s} for k, l, _, _, s in CASES], "biz": biz},
              open(os.path.join(HERE, "sens.json"), "w"), ensure_ascii=False, indent=1)
    print("基準", b)
