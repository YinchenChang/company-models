"""Qualcomm 個股閱讀頁 v2.0（從底層資料重做；重點優先、明細收合）。
資料：company-models qualcomm/dist 的個股模型活頁簿（計算程式輸出）。不讀任何舊 HTML、html.json、版面程式。
用法（在 company-models 根目錄或任一 worktree）：python3 markets/stock_pages/src/qualcomm.py 輸出.html 清單.json"""
import sys, os
import stocklib
stocklib.REPO = os.environ.get("REPO") or os.path.dirname(os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))))   # 本檔所在的 repo（worktree 亦可）
from hwfam import *

m = M("Qualcomm", "qualcomm/dist/*Qualcomm個股模型_v*.xlsx", unit="美元", munit="十億美元")
m.fyfmt = True
N, S, r, calc, U = m.N, m.S, m.r, m.calc, m.U
un, px, tp = m.unit, m.px, m.tp
m.noadj_why = "的歷史倍數有效年數不足"

# ── 核心問題：FY2026→FY2029 哪幾塊增、哪幾塊減（基準情境） ──
SEGS = [("手機（不含 Apple）", "手機（不含 Apple）"), ("Apple 數據機", "Apple 數據機"), ("車用", "車用"), ("IoT", "IoT（含 PC"), ("資料中心", "資料中心"), ("QTL 授權", "QTL 授權")]
sv = {nm: m.summ("圖8", "B", lab, cols="DEFG") for nm, lab in SEGS}
dlt = {nm: calc("圖8", f"{nm} 營收變動 FY2026→FY2029（基準）", v[3] - v[0], f"PL 摘要 {nm} FY2029 − FY2026") for nm, v in sv.items()}
loss = calc("圖8", "手機與 Apple 合計變動 FY2026→FY2029（基準）", dlt["手機（不含 Apple）"] + dlt["Apple 數據機"], "兩列相加")
gain = calc("圖8", "車用、IoT、資料中心合計變動 FY2026→FY2029（基準）", dlt["車用"] + dlt["IoT"] + dlt["資料中心"], "三列相加")
net = calc("圖8", "營收變動 FY2026→FY2029（基準）", sum(dlt.values()), "六塊相加")
ap = sv["Apple 數據機"]; dc = m.blk("表1", "B", "資料中心營收"); _t = m.r("PL", "情境 B：")
dcs = m.row("表1", "資料中心份額（情境 B）", "PL", m.r("PL", "資料中心份額", after=_t), "EFG", ["FY2027", "FY2028", "FY2029"])
mk = m.row("表1", "AI IT 資本支出（會計年度，情境 B）", "PL", m.r("PL", "AI IT 資本支出（會計年度）", after=_t), "EFG", ["FY2027", "FY2028", "FY2029"])
au = sv["車用"]; io = sv["IoT"]; hsx = sv["手機（不含 Apple）"]
dcA = m.blk("表1", "A", "資料中心營收"); dcC = m.blk("表1", "C", "資料中心營收")
j = r("Recon", "FY2029 資料中心 vs 公司目標"); co_dc29 = N("表1", "公司 FY2029 資料中心目標（下限）", "Recon", f"B{j}")
j = r("Recon", "FY2027 資料中心 vs 公司目標"); co_dc27 = N("表1", "公司 FY2027 資料中心目標", "Recon", f"B{j}")
j = r("Recon", "FY2029 EPS vs 公司目標"); co_eps29 = N("表1", "公司 FY2029 non-GAAP EPS 目標（下限）", "Recon", f"B{j}"); eps29 = N("表1", "模型 FY2029 non-GAAP EPS（基準）", "Recon", f"E{j}")
j = r("Recon", "FY2027 EPS vs 共識"); cons27 = N("表1", "共識 FY2027 non-GAAP EPS", "Recon", f"B{j}"); eps27 = N("表1", "模型 FY2027 non-GAAP EPS（基準）", "Recon", f"E{j}")
pe_own = N("表1", "本公司前瞻 P/E（共識）", "Val", f"B{r('Val', '本公司前瞻 P/E')}")
rm_ = m.rm
# 敏感度裡的同業名單案例
def sens_case(prefix, fig, label):
    jj = next(i for i in sorted(m.idx["Sens"]) if str(m.idx["Sens"][i].get("B", "")).startswith(prefix))
    return N(fig, label, "Sens", f"C{jj}")
tp_five = sens_case("同業比較法：同業加回 Arm、AMD", "圖1", "同業加回 Arm、AMD（前版五家）的加權目標價")
tp_noamd = sens_case("同業比較法：同業加回 Arm（", "圖1", "同業只去掉 AMD 的加權目標價")
tp_noarm = sens_case("同業比較法：同業加回 AMD（", "圖1", "同業只去掉 Arm 的加權目標價")
tp_two = sens_case("同業比較法：同業再去掉 Broadcom", "圖1", "同業只剩聯發科、NXP 的加權目標價")
tp_bb = sens_case("買回：每年股數淨減 2.5%", "圖1", "每年股數淨減 2.5% 的加權目標價")
tp_co = sens_case("公司說法：FY2027 資料中心", "圖1", "照公司 FY2027 資料中心與 IoT 說法的加權目標價")
tp_own10 = sens_case("同業比較法：目標倍數改用高通自己十年中位數", "圖1", "目標倍數用高通自己十年中位數的加權目標價")
_j = r("Val", "目標倍數（同業中位數"); tmult = N("表1", "目標倍數（同業中位數 × 歷史倍數調整）", "Val", f"B{_j}"); own10 = N("表1", "高通十年前瞻本益比中位數", "Val", f"D{_j}")
bd = calc("圖1", "中立與放空的界線（現價 × 0.75）", px * 0.75, "評等規則：下檔超過 25% 為放空")
tp_altw = sens_case("產業部署 GW 改用另一側讀數", "圖1", "產業部署改讀 Wattonomics 換算值的加權目標價")
# 本模型不做兩讀數並列目標價；Wattonomics 換讀只做敏感度一案（與 Coord 頁一致）
m.why_noalt = (f"本模型不另做兩讀數並列的目標價；量改讀 Wattonomics 換算值（資料中心層，⁠FY2027–FY2029 資料中心營收乘讀數比）列為敏感度一案："
               f"加權目標價 {fmt(tp_altw, 0)} {un}（相對模型 {spct(tp_altw / tp - 1)}，{rating(U(tp_altw))}）；FY2028 每股盈餘的影響見圖 4")
bbk = m.row("表1", "買回金額（情境 B）", "PL", m.r("PL", "買回金額", after=_t), "EF", ["FY2027", "FY2028"])
shB = m.row("表1", "稀釋股數（情境 B）", "PL", m.r("PL", "稀釋股數", after=_t), "EF", ["FY2027", "FY2028"])
props = [["Apple 數據機流失", f"FY2026 {fmt(ap[0], 1)} → FY2027 {fmt(ap[1], 1)} → FY2028 {fmt(ap[2], 1)} 十億美元", "假設。公司沒有揭露 Apple 晶片營收；FY2026 值由兩大客戶占比推估，之後只留美版高階機型"],
         ["手機（不含 Apple）", f"FY2026 {fmt(hsx[0], 1)} → FY2027 {fmt(hsx[1], 1)} → FY2029 {fmt(hsx[3], 1)}", "假設。公司說記憶體漲價壓抑手機廠需求；之後回到低成長"],
         ["車用", f"FY2026 {fmt(au[0], 1)} → FY2029 {fmt(au[3], 1)}", "公司第四季車用已年化約八十億美元；FY2029 公司目標一百億，基準接近目標（假設）"],
         ["資料中心份額", f"占 AI IT 資本支出 FY2027 {pct(dcs[0], 2)}、FY2029 {pct(dcs[2], 2)}（FY2029 AI IT 資本支出 {fmt(mk[2], 0)} 十億美元）", f"假設，沒有實證。FY2029 營收 {fmt(dc[3], 1)}，公司目標 {fmt(co_dc29, 0)} 以上；樂觀情境 {fmt(dcA[3], 1)}"],
         ["估值", f"現價是共識前瞻本益比 {fmt(pe_own, 1)} 倍；同業中位數 {fmt(m.pe_peer, 1)} 倍 × 歷史倍數調整 {fmt(rm_, 2)}", f"目標倍數 {fmt(tmult, 1)} 倍，比高通現在的 {fmt(pe_own, 1)} 倍和自己十年中位數 {fmt(own10, 1)} 倍都高一點。同業用聯發科、NXP、Broadcom 三家"],
         ["買回與股數", f"基準買回 FY2027 {fmt(bbk[0], 1)}、FY2028 {fmt(bbk[1], 1)} 十億美元；股數 {fmt(shB[0], 3)} → {fmt(shB[1], 3)} 十億股", f"買回只用模型自己的自由現金流（扣利息與股利、加回不付現的股票薪酬），均價是現價的 1.15 倍（假設）。前版每年淨減 2.5% 一年約需 88 億美元，現金流不夠，改回去是 {fmt(tp_bb, 0)} {un}（{rating(U(tp_bb))}）"]]
sec1 = m.sec1("模型的命題：營收＝手機（不含 Apple）＋Apple 數據機＋車用＋IoT＋資料中心＋QTL 授權；資料中心＝AI IT 資本支出（讀自 Siliconomics）× 高通份額。會計年度到 9 月底；金額為美元。", props,
              f"核心問題：資料中心推論與車用能否抵銷手機與 Apple 的流失。<b>基準情境 FY2026→FY2029 手機與 Apple 合計 {('增加 ' if loss >= 0 else '減少 ') + fmt(abs(loss), 1)}，車用、IoT、資料中心合計增加 {fmt(gain, 1)} 十億美元</b>；資料中心的份額是最大的假設。")
sec2 = m.sec_val(); sec3 = m.sec_sens(); sec4 = m.sec_rev()
sec5 = m.sec_pl(m.eps_take(), gaap="US GAAP", basis="美國一般公認會計原則（GAAP）稀釋 EPS。FY2026 含一次性的遞延稅資產備抵迴轉利益；公司與市場共識常用的 non-GAAP EPS 見表 6。FY2027 起為預估。")
c6 = m.seg(SEGS, y0=2026, how="資料中心＝AI IT 資本支出 × 高通份額（假設）；Apple 數據機與其他各塊用成長率（假設）。FY2026 的 Apple 拆分是推估，手機合計是實績。")
sec6 = sec("s6", "6　驅動因子（含分部營收推導）") + c6
c7 = m.scen3("c7", "圖 7", "資料中心營收：三個情境差多少？", "資料中心營收", "十億美元", d=1, ref=(co_dc29, f"公司 FY2029 目標 {fmt(co_dc29, 0)} 以上"),
             how=f"資料中心營收＝AI IT 資本支出（Siliconomics 部署 GW × 每 GW IT 資本支出，換成會計年度）× 高通份額。份額是假設：樂觀情境約等於公司目標（FY2027 {fmt(co_dc27, 0)}、FY2029 {fmt(co_dc29, 0)} 以上），基準與保守是模型自訂的折扣。FY2026 是非報導分部（含 QGOV、Modular）實績。")
rows8 = [[nm, fmt(sv[nm][0], 1), fmt(sv[nm][3], 1), ("+" if dlt[nm] >= 0 else "−") + fmt(abs(dlt[nm]), 1)] for nm, _ in SEGS]
c8 = card("c8", "圖 8", "成長線能抵銷手機與 Apple 的流失嗎？（FY2026→FY2029，基準）",
          f"手機與 Apple 合計{'增加' if loss >= 0 else '減少'} {fmt(abs(loss), 1)}，車用、IoT、資料中心合計增加 <b>{fmt(gain, 1)}</b> 十億美元；營收淨{'增加' if net >= 0 else '減少'} {fmt(abs(net), 1)}。<b>增量裡資料中心 {fmt(dlt['資料中心'], 1)}、車用 {fmt(dlt['車用'], 1)}</b>，資料中心靠的是份額假設。",
          bar_chart([nm for nm, _ in SEGS], [{"name": "FY2026→FY2029 營收變動", "y": [dlt[nm] for nm, _ in SEGS]}], "十億美元") + fold(table(["十億美元", "FY2026", "FY2029", "變動"], rows8), "展開分部營收表"),
          "各塊營收取自模型 PL 情境 B 摘要；FY2026 的 Apple 與非 Apple 拆分是推估（合計為實績）。", "PL 情境 B 摘要的分部列。")
c9 = m.scen3("c9", "圖 9", "Apple 數據機營收往哪裡走？", "Apple 數據機（晶片）", "十億美元", src="summ", cols="DEFG", d=1,
             how="10-K 寫明 Apple 往後主要用自研數據機。留存比例是假設：三個情境都在 FY2027 大幅下降、FY2028 起接近零。")
sec7 = sec("s7", "7　Qualcomm 專屬：流失與成長的對抵、資料中心、Apple") + c8 + c7 + c9
extra_rows = [m.recon_row("表6", "FY2027 資料中心 vs 公司目標", "FY2027 資料中心營收（基準）對 公司目標", d=1, unit="十億美元"),
              m.recon_row("表6", "FY2029 資料中心 vs 公司目標", "FY2029 資料中心營收（基準）對 公司目標下限", d=1, unit="十億美元"),
              m.recon_row("表6", "FY2029 車用 vs 公司目標", "FY2029 車用營收（基準）對 公司目標", d=1, unit="十億美元")]
sec8 = m.sec_recon(extra_rows=extra_rows)
inval = m.std_inval() + ["<b>營運面</b>：每季法說的資料中心營收（公司說 FY2027 第一季至少 6.5 億美元、逐季上升）、車用營收與手機營收是最直接的觀察點。",
                         "<b>上游</b>：Siliconomics 的部署 GW 或每 GW IT 資本支出修訂，資料中心營收會等比例變動（份額不變時）。"]
limits = ["資料中心份額沒有實證，是模型最大的假設；公司目標是有立場的說法。", "Apple 晶片營收公司未揭露，FY2026 值是推估。",
          "現金流折現把股票薪酬當費用、不加回；同業比較用 non-GAAP 每股盈餘（與同業共識同口徑），兩法口徑不同。", "買回假設把可用現金全部拿去買回。公司 FY2025 大致如此，FY2026 動用手上現金、買得更多。", "晶片出口管制法案（預計 ⁠2027 年 1 月 1 日成為法律）針對製造設備，對高通沒有直接營收影響，沒有放進模型。", "同業只有三家，而且 Broadcom 的 AI 占比遠高於高通，是最勉強的一家；NXP 沒有十年倍數資料，歷史倍數調整只用聯發科與 Broadcom 兩家。"]
pend = m.std_pend()
pend.insert(0, f"<b>同業名單怎麼定，會決定評等。</b>這一版用營收組合與成長率挑：聯發科（手機晶片）、NXP（車用與工業）、Broadcom（連網、射頻、客製晶片）。拿掉 Arm，因為它收授權費、不賣晶片，只對應高通約 13% 的營收；拿掉 AMD，因為重疊只有 PC 與剛起步的資料中心推論，成長快很多，而且兩邊模型互列同業。Broadcom 其實也不完全合格（AI 約占營收七成），而且現行三家的中位數就是它；留下是因為它和高通直接競爭，而且只剩兩家時中位數就是平均。"
            f"各種名單的加權目標價：現行三家 {fmt(tp, 0)}（{m.rate}）；加回 Arm、AMD 是 {fmt(tp_five, 0)}（{rating(U(tp_five))}）；只去掉 AMD 是 {fmt(tp_noamd, 0)}（{rating(U(tp_noamd))}）；只去掉 Arm 是 {fmt(tp_noarm, 0)}（{rating(U(tp_noarm))}）；再去掉 Broadcom、只剩兩家是 {fmt(tp_two, 0)}（{rating(U(tp_two))}）。放空界線是 {fmt(bd, 0)} {un}。")
SIL_V = open(os.path.join(stocklib.REPO, "siliconomics", "data", "CURRENT_SNAPSHOT"), encoding="utf-8").read().strip().split("snapshot_")[1].replace(".json", "")
sec9 = m.sec_data(inval, pend, limits, upstream=f"Siliconomics {SIL_V}（部署 GW、每 GW IT 資本支出）")
near = abs(tp / bd - 1) < 0.05
banner = m.std_banner("Qualcomm", f"放空界線是 {fmt(bd, 0)}：再拿掉 Broadcom 是 {fmt(tp_two, 0)}（{rating(U(tp_two))}），加回 AMD 與 Arm 是 {fmt(tp_five, 0)}（{rating(U(tp_five))}）。")
if near:
    banner = banner.replace("<p>", "<p><b>在門檻上，放空與中立都站得住，不宜單獨作為方向依據。</b>", 1)
obs = m.std_obs([
    f"<b>手機與 Apple 是確定的流失。</b>基準 FY2026→FY2029 手機與 Apple 合計{'增加' if loss >= 0 else '減少'} {fmt(abs(loss), 1)} 十億美元；Apple 晶片營收 FY2027 只剩 {fmt(ap[1], 1)}。",
    f"<b>資料中心是最大的變數。</b>基準 FY2029 {fmt(dc[3], 1)}、樂觀 {fmt(dcA[3], 1)}、保守 {fmt(dcC[3], 1)} 十億美元，公司目標 {fmt(co_dc29, 0)} 以上；份額沒有實證。",
    f"<b>模型比公司目標保守。</b>FY2029 non-GAAP 每股盈餘基準 {fmt(eps29, 2)} {un}，公司目標 {fmt(co_eps29, 0)} 以上；FY2027 基準 {fmt(eps27, 2)}，共識 {fmt(cons27, 2)}。"])
sec1, banner, obs = m.core(sec1, banner, obs, f"手機與 Apple 三年流失約 {fmt(abs(loss), 1)} 十億美元。車用、IoT 與資料中心補得回來，但最大的一塊是資料中心，目前只有 Meta 一家公布合作、金額未公布，份額還無法證實。市場已經給 {fmt(pe_own, 0)} 倍本益比，高於自己十年的 {fmt(own10, 0)} 倍；買回也只夠每年讓股數少約 1%。",
                           "資料中心每季營收與客戶數、車用營收、Apple 以外的手機出貨。", "情境差在資料中心份額、車用與 IoT 成長、QCT 毛利率。")
_unadj = calc("圖1", "不做歷史倍數調整的加權目標價", (m.tp_dcf + m.tp_craw) / 2, "現金流折現與未調整同業比較各半")
def _by_rate():
    """各種讀法依界線自動分組：會換評等的一組、不會換的一組。"""
    al = [("照公司 FY2027 資料中心與 IoT 說法", tp_co), ("每年股數淨減 2.5%", tp_bb), ("同業加回 Arm（等於前版五家只拿掉 AMD）", tp_noamd), ("同業再拿掉 Broadcom", tp_two), ("目標倍數用高通自己十年中位數", tp_own10)]
    grp = {}
    for nm, v in al:
        grp.setdefault(rating(U(v)), []).append(f"{nm} {fmt(v, 0)}")
    oth = [(k, v) for k, v in grp.items() if k != m.rate]; same_ = grp.get(m.rate, [])
    head = ("評等在門檻上，換一個讀法就可能變。" if near else "換一個讀法，評等就可能變。") if oth else "換幾種讀法，評等都不變。"
    return (f"<b>{head}</b>放空與中立的界線是 {fmt(bd, 0)} {un}。" + "".join(f"變成{k}：{'、'.join(v)}。" for k, v in oth) + (f"仍是{m.rate}：{'、'.join(same_)}。" if same_ else ""))


obs[2] = (_by_rate() +
          f"<br><b>兩種估值方法也不一致：</b>只看現金流折現 {fmt(m.tp_dcf, 0)}（{rating(U(m.tp_dcf))}），只看同業比較 {fmt(m.tp_cadj, 0)}（{rating(U(m.tp_cadj))}），不做歷史倍數調整 {fmt(_unadj, 0)}（{rating(U(_unadj))}）。")
m.finish("Qualcomm（QCOM）個股閱讀頁", "金額：美元；會計年度到 9 月底", banner, m.std_tiles(), obs, sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9, sys.argv)
# 頁首戳記：v2.0（從底層資料重做）
p = sys.argv[1]; t = open(p, encoding="utf-8").read()
# 表 5 註：共用樣板的「對帳中」一句不適用本模型，改與 Coord 頁一致
_old5 = "模型把日曆年 2027 年以後標為「對帳中」（上游兩層的量還沒對齊）。"
assert _old5 in t
t = t.replace(_old5, "資料中心營收讀 Siliconomics 基準部署量（Coord 頁）；Wattonomics 換算值不做並列目標價，只列為敏感度一案（加權目標價 " + fmt(tp_altw, 0) + " " + un + "，" + spct(tp_altw / tp - 1) + "；每股盈餘影響見圖 4）。")
open(p, "w", encoding="utf-8").write(t)   # 頁面版本由 fix_finish.py 依 fix_notes 填寫
