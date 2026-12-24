# 味之素敏感度快照（v0.4 起；樣板 kinsus/sens_kinsus.py）：每個案例以環境變數 AJ_OVERRIDE 覆寫 In 頁輸入後整本重建、
# 重算，讀加權目標價與 DCF 目標價，寫入 ajinomoto/sens.json；正式建置（build_ajinomoto.py → v04_post.py）寫入 Sens 頁「加權目標價相對基準」表。
# In 頁或模型改動後重跑一次，再正式建置。用法：python3 ajinomoto/sens_ajinomoto.py [暫存資料夾]
import glob, json, os, shutil, subprocess, sys
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
TMP = sys.argv[1] if len(sys.argv) > 1 else "/tmp/ajinomoto_x/sens"
BUILD = os.path.join(HERE, "build_ajinomoto.py")
env0 = {k: v for k, v in os.environ.items() if k not in ("AJ_OVERRIDE", "SIL_COORD_ALT", "COORD_RUN")}
_M = lambda pre, s, ys=(27, 28, 29): ";".join(f"{pre}_{y}={s}" for y in ys)
# (代號, 白話標籤, 低案覆寫, 高案覆寫, 設定說明)；@lo／@hi＝In 頁敏感度低／高欄
CASES = [
    ("pp", "ABF 漲價（低／高）", _M("pp", "@lo"), _M("pp", "@hi"), "價格指數 2027–2029：低 1.00／0.95／0.90、高 1.20／1.30／1.30（基準 1.12／1.15／1.12）"),
    ("pp0", "ABF 完全沒有漲價", _M("pp", "1.0"), None, "價格指數 2027–2029 都是 1.00"),
    ("fm", "電子材料全年業績改用上半年兩倍", None, "f_fm=146.6;f_fmbp=85.8;f_ho=432.8;f_hobp=105.3;f_rev=1780.6;f_bp=219.3;f_ni=140.98;f_eps=148.06", "公司 11 月 9 日的全年預測隱含下半年比上半年少約兩成；本列改成下半年與上半年相同（FM 營收 1,466 億、事業利益 858 億日圓），全公司數字同額增加"),
    ("asp", "每顆載板面積與層數年增（10%／22%）", "g_asp=@lo", "g_asp=@hi", "基準 18%，借自 Ibiden 模型"),
    ("ai", "AI 占電子材料營收（30%／50%）", "ai_sh=@lo", "ai_sh=@hi", "基準 40%；公司沒有揭露"),
    ("cap", "ABF 可出貨量上限（低／高）", _M("cap", "@lo"), _M("cap", "@hi"), "低 1.15／1.30／1.45、高 1.45／1.85／2.25（基準 1.30／1.55／1.80）"),
    ("rel", "味之素 ABF 份額（流失／維持）", _M("rel", "@lo"), _M("rel", "@hi"), "低 0.95／0.88／0.80、高 1.00（基準 1.00／0.97／0.95）"),
    ("cg", "ABF 單位成本年增（0%／6%）", "c_g=@lo", "c_g=@hi", "基準 3%"),
    ("msf", "調味料與食品利益率（13.5%／15.5%）", "m_sf=@lo", "m_sf=@hi", "基準約 14.4%"),
    ("gsf", "調味料與食品營收年增（2%／6%）", "g_sf=@lo", "g_sf=@hi", "基準 4%"),
    ("mff", "冷凍食品利益率（3%／6%）", "m_ff=@lo", "m_ff=@hi", "基準 4.5%；公司 2026 年度預測約 2.9%"),
    ("nibp", "淨利占事業利益（0.62／0.675）", "ni_bp=@lo", "ni_bp=@hi", "基準 0.643＝公司 11 月 9 日全年預測；0.675＝上半年實績"),
    ("shg", "股數年變動（-3%／0%）", "sh_g=@lo", "sh_g=@hi", "基準 -1.5%"),
]


def lab(ws, prefix):
    return next(r for r in range(1, ws.max_row + 1) if isinstance(ws.cell(r, 1).value, str) and ws.cell(r, 1).value.strip().startswith(prefix))


def run(jobs, sub):
    raw, rc = os.path.join(TMP, sub, "raw"), os.path.join(TMP, sub, "rc")
    shutil.rmtree(os.path.join(TMP, sub), ignore_errors=True); os.makedirs(raw); os.makedirs(rc)
    for nm, ov in jobs.items():
        subprocess.run([sys.executable, BUILD, os.path.join(raw, f"{nm}.xlsx")], check=True, env={**env0, "AJ_OVERRIDE": ov}, stdout=subprocess.DEVNULL)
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
