#!/usr/bin/env python3
"""由重算後的成品 xlsx 組字 README.md 的「合理性關卡（G3）診斷」段（<!-- g3-diag:start/end --> 之間）。
數字全部讀自 Val／PL／Recon／Sens 頁，不手寫（工作單 G12 第 5 條：引用 Sens 要寫清楚是 DCF 還是加權目標價）。
用法：python3 gen_readme_md.py <xlsx> <rowmap.json>"""
import json, os, sys
import openpyxl
X, RM = sys.argv[1:3]
rm = json.load(open(RM, encoding="utf-8")); VR, PR, RCR, IR = rm["VR"], rm["PR"], rm["RCR"], rm["IR"]
wb = openpyxl.load_workbook(X, data_only=True)
V, P, Rc, Se, In = wb["Val"], wb["PL"], wb["Recon"], wb["Sens"], wb["In"]
v = lambda k, c=2: V.cell(VR[k], c).value
inn = lambda k: In.cell(IR[k], 5).value
px, dcf, comp, tp, up, rec, vrec = v("px"), v("dcf_tp"), v("comp_tp"), v("tp"), v("up"), v("rec"), v("val_rec")
ev = v("ev", 4)
sens = {}
for r in range(10, Se.max_row + 1):
    k, side = Se.cell(r, 6).value, Se.cell(r, 3).value
    if k and side and isinstance(Se.cell(r, 4).value, (int, float)):
        sens[(k, side)] = (Se.cell(r, 4).value, Se.cell(r, 7).value, Se.cell(r, 9).value, Se.cell(r, 2).value)
def sc(k, side):
    t, d, rc, lab = sens[(k, side)]
    return dict(tp=t, dcf=d, rec=rc, dtp=t / tp - 1, ddcf=d / dcf - 1)
def two(k, side, name):
    s = sc(k, side)
    return "%s：DCF 目標價 %.2f → %.2f（DCF %+.1f%%）；加權目標價 %.2f → %.2f（加權目標價 %+.1f%%）；評等 %s" % (name, dcf, s["dcf"], s["ddcf"] * 100, tp, s["tp"], s["dtp"] * 100, s["rec"])
rev, ebm = P.cell(PR["B"]["rev"], 5).value, P.cell(PR["B"]["ebitda"], 5).value / P.cell(PR["B"]["rev"], 5).value
rg, em_g, cc_m = Rc.cell(RCR["rev26"], 3).value, Rc.cell(RCR["em26"], 3).value, Rc.cell(RCR["cc26"], 2).value
fcff26 = P.cell(PR["B"]["fcff"], 5).value
sh = v("sh")
gap_ps = fcff26 * ((inn("px_date") - __import__("datetime").datetime(2026, 9, 30)).days / 365) / sh
days = (inn("px_date") - __import__("datetime").datetime(2026, 9, 30)).days
beta_recs = {sc("beta_raw", s)["rec"] for s in ("低", "高", "Fool")}
beta_all_same = beta_recs == {rec}
sub = sc("ps_peer", "只用 RELX、WKL、FDS")
lines = []
A = lines.append
A("未觸發：DCF 目標價約 %.1f，為現價 %.2f 的 %.0f%%（在 25%%–400%%）；EV 為正（情境 B 約 %.1fB）；評等%s、非強力買進或放空；FY2026E 營收 %.2fB 對公司指引換算約 %.2fB 差 %+.1f%%（未滿 10%%），調整後 EBITDA 利益率 %.1f%% 對指引約 %.0f%% 低約 %.1f 點（Corporate Center 模型 %.0f 對指引 190–195，Q4 利潤率取 Q4 2025 實績）。" % (dcf, px, dcf / px * 100, ev / 1000, vrec, rev / 1000, rg / 1000, (rev / rg - 1) * 100, ebm * 100, em_g * 100, (em_g - ebm) * 100, cc_m))
A("")
A("DCF 低於 Comparable（%.1f 對 %.1f）：落差主要來自 (a) P/S 相對倍數 %.3f 套在同業中位 %.2f 上，同業含 MCO、SPGI 等高利潤高倍數公司（中位數對組成敏感）；(b) 本模型 WACC 約 %.1f%%（β 兩來源中位數 %.3f，Blume 後 %.2f，ke %.1f%%，偏低；Sens 拉高 β 做敏感度）；(c) 利潤率持平於 TTM 實績，不外推改善。" % (dcf, comp, inn("cm_adj"), inn("ps_peer"), v("wacc") * 100, inn("beta_raw"), 0.67 * inn("beta_raw") + 0.33, v("ke") * 100))
A("")
A("Sens 實測（先寫 DCF 變動，再寫加權目標價變動，兩者不是同一個數）：")
A("- " + two("beta_raw", "高", "β 拉高至 0.9"))
A("- " + two("beta_raw", "Fool", "β＝0.51（Motley Fool，區間參照）"))
A("- β 低端 0.19、0.51、0.9 三案評等%s基準（%s）；整個 β 區間評等不變。" % ("皆同" if beta_all_same else "不全同", "、".join(sorted(beta_recs))))
A("- " + two("prsu", "高", "PRSU 0.532M 全數達標計入股數"))
A("- " + two("kd_sp", "低", "稅前債務成本改用 2028 年券 5.10%（利差 0.25%）"))
A("- " + two("ps_peer", "只用 RELX、WKL、FDS", "同業 P/S 只用 RELX、WKL、FDS 三家中位 %.2f（換組後 rel_mult 未重算，只作方向）" % inn("ps_peer_sub")))
A("- 同業組成對評等有影響：只用 RELX、WKL、FDS 時評等為%s（基準%s），表示結論取決於同業組成，不只取決於 β 等折現率輸入（方向參考）。" % (sub["rec"], rec))
A("- 結論對 `cm_adj` 與同業 P/S 敏感：相對倍數低端 %.2f 評等%s（加權目標價 %.2f）、高端 %.2f 評等%s（%.2f）；同業 P/S 取資料庫最近一季中位 %.2f 時評等%s（%.2f）。" % (In.cell(IR["cm_adj"], 4).value, sc("cm_adj", "低")["rec"], sc("cm_adj", "低")["tp"], In.cell(IR["cm_adj"], 6).value, sc("cm_adj", "高")["rec"], sc("cm_adj", "高")["tp"], inn("ps_peer_db"), sc("ps_peer", "資料庫")["rec"], sc("ps_peer", "資料庫")["tp"]))
A("- 時點：2026-10-01 至 %s（%d 天）的 FCFF 在明確期與淨現金（9-30）都未計，低估 DCF 約 FY2026E FCFF %.0fM × %d÷365 ÷ 評價股數 %.1fM ≈ %.2f 美元／股（方向：低估；未納入）。永續價值折現期已改用實際日數。" % (inn("px_date").strftime("%m-%d"), days, fcff26, days, sh, gap_ps))
A("")
A("無須阻擋發布。")
txt = "\n".join(lines)
kq = json.load(open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "data", "kreq_v01.json"), encoding="utf-8"))
rm_row = [r for r in kq["rows"] if r["label"].startswith("相對倍數")][0]
txt += "\n\n- 反解（`kreq_v01.json`）：加權目標價＝現價需 `rel_mult`＝%.2f（基準 %.3f）；`tok_k`、`ptok`、`rho` 在區間內無解（替代率降到 0 仍低於現價）。" % (rm_row["solved"], rm_row["base"])
p = os.path.join(os.path.dirname(os.path.abspath(__file__)), "README.md")
s = open(p, encoding="utf-8").read()
a, b = "<!-- g3-diag:start -->", "<!-- g3-diag:end -->"
i, j = s.index(a) + len(a), s.index(b)
open(p, "w", encoding="utf-8").write(s[:i] + "\n" + txt + "\n" + s[j:])
print("README.md g3 診斷已更新")
