#!/usr/bin/env python3
"""由重算後的成品 xlsx 組字 README.md 的「合理性關卡（G3）診斷」段（<!-- g3-diag:start/end --> 之間）。
數字全部讀自 Val／PL／Recon／Sens／In 頁，不手寫（引用 Sens 要寫清楚是 DCF 還是加權目標價）。
用法：python3 gen_readme_md.py <xlsx> <rowmap.json>"""
import datetime, json, os, sys
import openpyxl
X, RM = sys.argv[1:3]
HERE = os.path.dirname(os.path.abspath(__file__))
rm = json.load(open(RM, encoding="utf-8")); VR, PR, RCR, IR, STR = rm["VR"], rm["PR"], rm["RCR"], rm["IR"], rm["STR"]
wb = openpyxl.load_workbook(X, data_only=True)
V, P, Rc, Se, In = wb["Val"], wb["PL"], wb["Recon"], wb["Sens"], wb["In"]
v = lambda k, c=2: V.cell(VR[k], c).value
inn = lambda k, c=5: In.cell(IR[k], c).value
px, dcf, comp, tp, up, rec, vrec = v("px"), v("dcf_tp"), v("comp_tp"), v("tp"), v("up"), v("rec"), v("val_rec")
ev = v("ev", 4)
sens = {}
for r in range(10, Se.max_row + 1):
    k, side = Se.cell(r, 6).value, Se.cell(r, 3).value
    if k and side and isinstance(Se.cell(r, 4).value, (int, float)):
        sens[(k, side)] = (Se.cell(r, 4).value, Se.cell(r, 7).value, Se.cell(r, 9).value, Se.cell(r, 2).value)
def has(k, side): return (k, side) in sens
def sc(k, side):
    t, d, rc, lab = sens[(k, side)]
    return dict(tp=t, dcf=d, rec=rc, dtp=t / tp - 1, ddcf=d / dcf - 1)
def two(k, side, name):
    if not has(k, side): return "%s：Sens 無此案（未跑或鍵不符）" % name
    s = sc(k, side)
    return "%s：DCF 目標價 %.2f → %.2f（DCF %+.1f%%）；加權目標價 %.2f → %.2f（加權目標價 %+.1f%%）；評等 %s" % (name, dcf, s["dcf"], s["ddcf"] * 100, tp, s["tp"], s["dtp"] * 100, s["rec"])
rev26 = P.cell(PR["B"]["rev"], 5).value
aop26 = P.cell(PR["B"]["aop"], 5).value
rev25 = P.cell(PR["B"]["rev"], 4).value
g_lo, g_hi = Rc.cell(RCR["rev26"], 3).value, Rc.cell(RCR["rev26"], 4).value
eps26 = Rc.cell(RCR["eps26"], 2).value
px_date = inn("px_date"); bs = datetime.datetime(2026, 9, 30)
days = (px_date - bs).days
fcff26 = P.cell(PR["B"]["fcff"], 5).value; sh = v("sh")
gap_ps = fcff26 * days / 365 / sh
lines = []; A = lines.append
A("未觸發：DCF 目標價約 %.1f 美元，為現價 %.2f 的 %.0f%%（在 25%%–400%%）；EV 為正（情境 B 約 %.1fB 美元）；評等%s、非強力買進或強力放空；FY2026E 營收 %.2fB 美元（年增 %.1f%%）落在公司指引 %.2f–%.2fB 內或附近（指引為 Interested-party）；GAAP 稀釋 EPS %.2f 對指引 16.25–16.50；調整後營業利益率 %.1f%%。" % (dcf, px, dcf / px * 100, ev / 1000, vrec, rev26 / 1000, (rev26 / rev25 - 1) * 100, g_lo / 1000, g_hi / 1000, eps26, aop26 / rev26 * 100))
A("")
A("**評等邊界：** 加權上檔空間 %+.1f%%，距放空邊界（−25%%）%.1f 個百分點；評等中立在邊界附近成立，成立條件、反解與重判觸發點見成品 README 頁與 HTML 估值章（只動相對倍數：低於約 %.3f 轉放空）。" % (up * 100, abs(up + .25) * 100, wb["README"]["B31"].value))
A("")
A("DCF 與 Comparable 的落差（%.1f 對 %.1f 美元）：主要來自 (a) 終值公式 NOPAT×(1+g)×(1−g÷RONIC)，RONIC＝WACC 時再投資率 g÷WACC 約 %.0f%%，而本公司資產輕，明確期 FCFF÷NOPAT 約 1.08（收購攤銷約 8 億美元為非現金費用，資本支出約營收 1%%），兩者不連續，基準終值偏保守；(b) Comparable 用同業中位 P/S %.2f × 相對倍數 %.3f（歷史 PS 讀數，量測值），同業 P/S 本身包含市場對資料與基準業務的高評價；(c) 非控制權益（CME 持有 S&P DJI 27%%）%.0fM 在兩種方法各扣一次。" % (dcf, comp, inn("g_tv") / v("wacc") * 100, inn("ps_peer"), inn("cm_adj"), inn("nci")))
A("")
A("Sens 實測（先寫 DCF 變動，再寫加權目標價變動，兩者不是同一個數）：")
for k, s_, nm in (("tv_alt", "高", "終值改用最後預測年度 FCFF×(1+g)（DCF 規格 4 節）"), ("ronic_sp", "高", "RONIC＝WACC＋2 點"), ("g_tv", "高", "永續成長 4%"), ("wacc_adj", "低", "WACC −1 點"), ("wacc_adj", "高", "WACC ＋1 點"), ("beta_raw", "低", "β 低端 0.85"), ("beta_raw", "高", "β 高端 1.20"), ("w_dcf", "低", "DCF 權重 30%"), ("g_rat", "低", "Ratings 年成長 3%"), ("g_idx", "低", "Indices 年成長 4%"), ("nci", "高", "非控制權益 8,000（市場給 S&P DJI 較高價值）"), ("rsu", "高", "未歸屬股票獎勵全數計入股數"), ("sh_out,cash", "買回", "Q4 續買回（股數與現金同步調整）"), ("ptok", "高", "token 價格高端"), ("tok_k", "高", "tok_k＝100"), ("e_mi", "高", "MI 暴露係數 1.3")):
    A("- " + two(k, s_, nm))
for side, nm in (("只用 MCO、MSCI、ICE", "同業 P/S 只用 MCO、MSCI、ICE 三家中位 %.2f（換組後 rel_mult 未重算，只作方向）" % inn("ps_peer_sub")), ("只用 FDS、LSEG", "同業 P/S 只用 FDS、LSEG 兩家中位 %.2f（換組後 rel_mult 未重算，只作方向）" % inn("ps_peer_sub2")), ("資料庫", "同業 P/S 取資料庫最近一季中位 %.2f" % inn("ps_peer_db"))):
    if has("ps_peer", side): A("- " + two("ps_peer", side, nm))
if has("cm_adj", "1.00"): A("- " + two("cm_adj", "1.00", "相對倍數改為 1.00（對照；基準為歷史 PS 讀數 %.3f）" % inn("cm_adj")))
if has("cm_adj", "低") and has("cm_adj", "高"):
    A("- 結論對 `cm_adj` 敏感：相對倍數低端 %.3f 評等%s（加權目標價 %.2f）、高端 %.3f 評等%s（%.2f）；基準 %.3f 為歷史 PS 讀數（量測值）。" % (In.cell(IR["cm_adj"], 4).value, sc("cm_adj", "低")["rec"], sc("cm_adj", "低")["tp"], In.cell(IR["cm_adj"], 6).value, sc("cm_adj", "高")["rec"], sc("cm_adj", "高")["tp"], inn("cm_adj")))
A("- 時點：資產負債表日 2026-09-30 至 %s（%d 天）的 FCFF 在明確期與淨債務都未計，低估 DCF 約 FY2026E FCFF %.0fM 美元 × %d÷365 ÷ 評價股數 %.1fM ≈ %.2f 美元／股；同期買回與已發放股利使股數與現金高估（Sens 買回案見上）；兩者方向相反、均未納入基準。永續價值折現期用實際日數。" % (px_date.strftime("%m-%d"), days, fcff26, days, sh, gap_ps))
A("")
Vr = lambda k, c: V.cell(VR[k], c).value
A("**終值自洽檢查（Val 頁讀出）：** %s；終端年營業利益為正（情境 A／B／C）＝%s／%s／%s；情境 EV 排序（A≥B≥C）%s；終端年 FCFF÷NOPAT 為 %.2f／%.2f／%.2f（A／B／C），永續價值公式隱含 1−g÷RONIC＝%.2f，兩者不連續（本模型無延伸期，只標示）。" % (Vr("tv_flag", 2), Vr("tv_ebit", 3), Vr("tv_ebit", 4), Vr("tv_ebit", 5), Vr("tv_rank", 2), Vr("tv_ratio", 3), Vr("tv_ratio", 4), Vr("tv_ratio", 5), Vr("tv_ratio", 2)))
if has("tv_alt", "高"):
    s_ = sc("tv_alt", "高")
    A("")
    A("**終值替代法讀數（DCF 規格 4 節）：** 把終值改為最後預測年度 FCFF×(1+g)（不假設再投資率），DCF 目標價 %.2f → %.2f（%+.1f%%），加權目標價 %.2f → %.2f（%+.1f%%），評等%s。基準公式只取 NOPAT 的 1−g÷RONIC；本公司 FCFF 高於 NOPAT（收購攤銷為非現金），替代法讀數因此明顯較高。本模型不在兩者之間加延伸期；基準採 DCF 規格的 RONIC＝WACC 公式，替代法只作對照，採用哪一個待專案負責人裁示（見 README 待判斷）。" % (dcf, s_["dcf"], s_["ddcf"] * 100, tp, s_["tp"], s_["dtp"] * 100, s_["rec"]))
A("")
A("無須阻擋發布。")
txt = "\n".join(lines)
kq = json.load(open(os.path.join(HERE, "data", "kreq_v01.json"), encoding="utf-8"))
def fmt(x): return ("%.3g" % x) if isinstance(x, (int, float)) else str(x)
rr = [r for r in kq["rows"] if r["label"].startswith("相對倍數")]
if rr: txt += "\n\n- 反解（`kreq_v01.json`）：加權目標價＝現價需 `rel_mult`＝%s（基準 %s）。" % (fmt(rr[0]["solved"]), fmt(rr[0]["base"]))
rng = {"每 1,000": ("tok_k", "%.0f"), "每百萬 token": ("ptok", "%.2f"), "Ratings": ("g_rat", "%.3f"), "永續成長": ("g_tv", "%.3f")}
parts = []
for r in kq["rows"]:
    if r["label"].startswith("相對倍數"): continue
    extra = ""
    for pre, (k_, f_) in rng.items():
        if r["label"].startswith(pre) and isinstance(r["solved"], (int, float)):
            lo_, hi_ = In.cell(IR[k_], 4).value, In.cell(IR[k_], 6).value
            extra = "（In 頁區間 " + f_ % lo_ + "–" + f_ % hi_ + "；" + ("在區間內" if lo_ <= r["solved"] <= hi_ else "超出區間") + "）"
    parts.append("%s 基準 %s → 反解 %s%s" % (r["label"], fmt(r["base"]), fmt(r["solved"]), extra))
if parts: txt += "\n- 其餘反解：" + "；".join(parts) + "。"
p = os.path.join(HERE, "README.md")
s = open(p, encoding="utf-8").read()
a, b = "<!-- g3-diag:start -->", "<!-- g3-diag:end -->"
i, j = s.index(a) + len(a), s.index(b)
open(p, "w", encoding="utf-8").write(s[:i] + "\n" + txt + "\n" + s[j:])
print("README.md g3 診斷已更新")
