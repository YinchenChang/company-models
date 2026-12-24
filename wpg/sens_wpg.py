# 大聯大敏感度快照（比照 abb/sens_abb.py）：每個案例以環境變數 WPG_OVERRIDE 覆寫 In 頁輸入後整本重建、LibreOffice 重算，讀加權目標價與 DCF，寫入 wpg/sens.json；
# 正式建置（build_wpg.py）讀入 Sens 頁下段「經營輸入的整本重算快照」。In 頁或模型改動後重跑一次，再正式建置（否則 Sens 頁模型狀態顯示 STALE）。
# 用法：python3 wpg/sens_wpg.py [暫存資料夾，預設 /tmp/wpg_w/sens]；LO_PROFILE 指定 LibreOffice 私有設定檔。
import glob, json, os, shutil, subprocess, sys
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
TMP = sys.argv[1] if len(sys.argv) > 1 else "/tmp/wpg_w/sens"
BUILD = os.path.join(HERE, "build_wpg.py")
env0 = {k: v for k, v in os.environ.items() if k not in ("WPG_OVERRIDE", "WPG_SNAP")}
grp = lambda ks, side: ";".join(f"{k}={side}" for k in ks)
G = lambda ks: (ks, grp(ks, "@lo"), grp(ks, "@hi"))
CASES = [
    ("mem_mix", "記憶體占營收的校準（FY2025、1Q26、4Q26）低／高", *G(["mem_25", "mem_q1", "mem_q4"]), "FY2025 22%／28%、1Q26 40%／50%、4Q26 54%／60%（基準 25%／45%／57%）；只改兩產品線的起點"),
    ("gm27", "記憶體產品線營收年增 FY2027 低／高", *G(["g_mem_27"]), "−50%／−10%（基準 −30%）"),
    ("gm28", "記憶體產品線營收年增 FY2028 低／高", *G(["g_mem_28"]), "−30%／0%（基準 −15%）"),
    ("gmlr", "記憶體產品線營收年增 FY2029–FY2032 低／高", *G(["g_mem_lr"]), "0%／5%（基準 2%）"),
    ("gn27", "非記憶體產品線營收年增 FY2027 低／高", *G(["g_nm_27"]), "0%／10%（基準 5%）"),
    ("gn28", "非記憶體產品線營收年增 FY2028 低／高", *G(["g_nm_28"]), "2%／10%（基準 6%）"),
    ("gnlr", "非記憶體產品線營收年增 FY2029–FY2032 低／高", *G(["g_nm_lr"]), "2%／6%（基準 4%）"),
    ("dg", "情境 A／C 的營收年增差距 低／高", *G(["dg_up", "dg_dn"]), "A 加 3%／7%、C 減 7%／15%（基準 5%／10%）；只動 A、C"),
    ("gmf", "毛利率 3.6%／4.2%（FY2027 起）", *G(["gm_f"]), "只影響損益表分項（營業利益由營業利益率推得），目標價不變為預期"),
    ("om27", "營業利益率 FY2027 低／高", *G(["opm_27"]), "2.0%／2.6%（基準 2.3%）；FY2028 取 FY2027 與長期值的平均"),
    ("omlr", "營業利益率 FY2029–FY2032（長期）低／高", *G(["opm_lr"]), "1.54%／2.1%（基準 1.8%）"),
    ("dm", "情境 A／C 的營業利益率差距 低／高", *G(["dm_up", "dm_dn"]), "A 加 0.1／0.3pt、C 減 0.3／0.5pt；只動 A、C"),
    ("nop", "業外淨額占營收 −0.45%／−0.15%", *G(["nop_pct"]), "基準 −0.30%；只影響 EPS 與 Comparable（DCF 不含業外）"),
    ("nir", "淨利 ÷ 稅前 0.74／0.82", *G(["nir"]), "基準 0.78；只影響 EPS 與 Comparable"),
    ("shg", "股數年變動 0%／+2%（可轉債轉換）", *G(["sh_g"]), "低＝基準 0%；高＝第四次可轉債全數轉換"),
    ("q4", "4Q26 財測 低／高（營收、毛利率、營業利益率、淨利同時取財測區間兩端）", *G(["q4_rev", "q4_gm", "q4_opm", "q4_ni"]), "營收 480／530、營業利益率 3.04%／3.12%、淨利 8.976／10.168"),
    ("wpb", "Comparable 內 P/B 法權重 0／1", *G(["w_pb"]), "低＝只用前瞻 P/E 法、高＝只用 P/B 法（基準各半）"),
    ("pref", "特別股請求額 0（已贖回）", *G(["pref_v"]), "甲種特別股 2024-12-27 已收回、無乙種（v0.1.1）；低＝高＝基準 0，本案例不再改變目標價，保留供對照"),
    ("inv", "長期投資 0／帳面", *G(["inv_v"]), "低＝長期投資不計（組成未拆）；高＝基準帳面 21.924"),
    ("da", "折舊攤銷 ÷ 營收 0.08%／0.16%", *G(["fc_da"]), "基準 0.12%"),
    ("kd", "稅前債務成本 kd 3.3%／5.5%", *G(["kd"]), "基準 4.4%；低＝新台幣借款為主、高＝美元借款為主"),
    ("tax", "WACC 與 NOPAT 稅率 17%／25%", *G(["tax_w"]), "基準 20%；同時影響 NOPAT、債務稅盾與 β 重新加槓桿"),
    ("bmix", "β 取兩來源 Blume 調整後中位數（摩根士丹利 1.34、Yahoo 0.05）", *G(["beta_mix"]), "低＝基準（只用摩根士丹利）；高＝兩來源平均後去槓桿、Blume 調整（第二來源判為異常，見判斷題）"),
    ("wts", "情境權重：全給保守 C／全給樂觀 A", ["tp_wA", "tp_wB", "tp_wC"], "tp_wA=0;tp_wB=0;tp_wC=1", "tp_wA=1;tp_wB=0;tp_wC=0", "基準權重 A 0.3／B 0.5／C 0.2"),
]


def lab(ws, prefix):
    return next(r for r in range(1, ws.max_row + 1) if isinstance(ws.cell(r, 1).value, str) and ws.cell(r, 1).value.strip().startswith(prefix))


def run(jobs, sub):
    raw, rc = os.path.join(TMP, sub, "raw"), os.path.join(TMP, sub, "rc")
    shutil.rmtree(os.path.join(TMP, sub), ignore_errors=True); os.makedirs(raw); os.makedirs(rc)
    for nm, env in jobs.items():
        subprocess.run([sys.executable, BUILD, os.path.join(raw, f"{nm}.xlsx")], check=True, env={**env0, **env}, stdout=subprocess.DEVNULL)
    subprocess.run(["soffice"] + ([f"-env:UserInstallation={os.environ['LO_PROFILE']}"] if os.environ.get("LO_PROFILE") else [])
                   + ["--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", rc] + sorted(glob.glob(os.path.join(raw, "*.xlsx"))),
                   check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    return rc


def read(rc, nm):
    wb = openpyxl.load_workbook(os.path.join(rc, f"{nm}.xlsx"), data_only=True)
    V = wb["Val"]
    return dict(tp=V.cell(lab(V, "目標價（DCF 與 Comparable 加權）"), 2).value, dcf=V.cell(lab(V, "DCF 目標價（情境加權）"), 2).value)


rc0 = run({"base": {"WPG_SNAP": "1"}}, "base")
b = read(rc0, "base")
JOBS = {}
for key, _, ks, lo, hi, _ in CASES:
    JOBS[f"{key}__lo"] = {"WPG_OVERRIDE": lo}; JOBS[f"{key}__hi"] = {"WPG_OVERRIDE": hi}
rc = run(JOBS, "cases")
biz = {}
for nm in JOBS:
    k, side = nm.split("__")
    r = read(rc, nm)
    biz.setdefault(k, {})["低" if side == "lo" else "高"] = dict(tp=r["tp"], dcf=r["dcf"])
    print(f"{nm:12s} 加權 {r['tp']:.2f}（{r['tp'] / b['tp'] - 1:+.2%}）DCF {r['dcf']:.2f}")
out = {"_base": b, "cases": [{"key": k, "label": l, "keys": "、".join(ks), "setting": s} for k, l, ks, _, _, s in CASES], "biz": biz}
json.dump(out, open(os.path.join(HERE, "sens.json"), "w"), ensure_ascii=False, indent=1)
print("基準", b)
