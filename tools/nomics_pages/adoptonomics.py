"""Adoptonomics 閱讀頁：誰在付錢買 AI、多少企業與員工在用、用得多深、划不划算、誰被替代。
資料：software_ai/adoptonomics/data/*.csv；模型商營收依 vendor_refs.csv 的位置讀 anthropic、openai 兩個個股模型的來源表。"""
import os
ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))  # repo 根目錄
import csv, glob, re, sys, statistics
from lib import *

P = "Adoptonomics"
_tag = tag


def tag(t):
    """本頁把英文標籤換成中文，顏色沿用共用樣式。"""
    s_ = _tag(t)
    for en, zh in (("Interested-party", "利害關係人說法"), ("Verified", "可公開查證"), ("Derived", "換算"), ("Analogy", "類比"), ("Assumed", "假設")):
        s_ = s_.replace(en, zh)
    return s_


B = os.path.join(ROOT, "software_ai/adoptonomics/data/")
rd = lambda f: list(csv.DictReader(open(B + f, encoding="utf-8-sig")))
IND = {r["id"]: r for r in rd("indicators.csv")}
BR = {r["name"]: r for r in rd("bridge_inputs.csv")}
TS = rd("timeseries.csv")
cards = []


def num(s):
    try:
        return float(s)
    except (TypeError, ValueError):
        return None


def ev(expr, fig, label):
    """指標表的值可能是數字，或「=BR_a/BR_b*100」這種只含 bridge_inputs 名稱的算式。"""
    v = num(expr)
    if v is not None:
        return reg(P, fig, label, v, "indicators.csv 值欄")
    if not expr or "OUT_" in expr:
        return None
    e = expr.lstrip("=")
    names = re.findall(r"BR_\w+", e)
    for n_ in sorted(set(names), key=len, reverse=True):
        e = e.replace(n_, repr(float(BR[n_]["值"])))
    return reg(P, fig, label, eval(e, {"__builtins__": {}}), f"indicators.csv 算式 {expr}（bridge_inputs.csv 值）")


def ival(i, fig, prev=False):
    r = IND[i]
    return ev(r["前值" if prev else "值"], fig, f"{i} {'前值' if prev else '值'}（{r['單位']}）")


def series(i, fig):
    rows = [r for r in TS if r["id"] == i]
    return [r["期間"] for r in rows], [reg(P, fig, f"{i} {r['期間']}", float(r["值"]), f"timeseries.csv {i}") for r in rows]


def br(n, fig, label=None):
    return reg(P, fig, label or BR[n]["說明"], float(BR[n]["值"]), f"bridge_inputs.csv {n}")


# 模型商營收：vendor_refs.csv 只存位置，值讀兩家個股模型的來源表
VREF = {r["name"]: r for r in rd("vendor_refs.csv")}
_src = {}


def vr(n, fig):
    r = VREF[n]
    if r["檔案"] not in _src:
        _src[r["檔案"]] = {x["id"]: x for x in csv.DictReader(open(os.path.join(ROOT, r["檔案"]), encoding="utf-8-sig"))}
    return reg(P, fig, f"{r['說明']}（{r['期間']}，{r['單位']}）", float(_src[r["檔案"]][r["來源id"]]["value"]), f"{r['檔案']} {r['來源id']}")


def yi(v, d=0):
    """十億 → 億（內文用）。"""
    return fmt(v * 10, d) + " 億"


def der(fig, label, v, how):
    return reg(P, fig, label, v, how)


# ---------- 圖1 誰收到錢
qv = ["25Q1", "25Q2", "25Q3", "25Q4", "26Q1", "26Q2", "26Q3"]
ant = [vr(f"VR_ANT_{x}", "圖1") for x in qv]
oai = [None] * 4 + [vr(f"VR_OAI_{x}", "圖1") for x in qv[4:]]
oai25, oaih1 = vr("VR_OAI_FY25", "圖1"), br("BR_OaiH1_2025", "圖1")
oaih2q = der("圖1", "OpenAI 2025 下半年平均單季營收", (oai25 - oaih1) / 2, "（FY2025 − 上半年）÷ 2")
ant_x = der("圖1", "Anthropic 2026Q3 ÷ 2025Q3", ant[-1] / ant[2], "季營收相除")
oai_x = der("圖1", "OpenAI 2026Q3 ÷ 2025 下半年平均單季", oai[-1] / oaih2q, "季營收 ÷ 下半年平均單季")
tot = der("圖1", "兩家合計 2026Q3 單季營收", ant[-1] + oai[-1], "相加；兩家認列口徑不同")
tot1 = der("圖1", "兩家合計 2026Q1 單季營收", ant[4] + oai[4], "相加；兩家認列口徑不同")
oai_rr, oai_m, oai_me, oai_miss = (vr(k, "圖1") for k in ("VR_OAI_RR", "VR_OAI_MOM", "VR_OAI_MOM_ENT", "VR_OAI_MISS"))
ant_rr, ant_rr0, oai_eq, oai_mc, oai_biz, ant_mkt = (vr(k, "圖1") for k in ("VR_ANT_RR", "VR_ANT_RR0930", "VR_OAI_ENTQOQ", "VR_OAI_MOM_CON", "VR_OAI_BIZMISS", "VR_ANT_MKT"))
aq, oq = der("圖1", "Anthropic 季增", ant[-1] / ant[-2] - 1, "2026Q3 ÷ 2026Q2 − 1"), der("圖1", "OpenAI 季增", oai[-1] / oai[-2] - 1, "2026Q3 ÷ 2026Q2 − 1")
assert 0.4 < min(aq, oq) and max(aq, oq) < 0.5 and ant_rr / ant_rr0 > 1.1, "圖1：第三季同步、第四季分化的說法要改"
assert ant[-1] > oai[-1] and all(b > a for a, b in zip(ant, ant[1:])) and all(b > a for a, b in zip(oai[4:], oai[5:])), "圖1：季營收不再逐季上升或排名改變"
assert oai_me < oai_m < oai_mc and oai_m < 0.05, "圖1：OpenAI 近月放慢的說法要改"
cards.append(card("c1", "圖 1｜金額", "企業和消費者付給模型商的錢，實際成長多快？",
    f"兩家最大的獨立模型商 2026 年第三季合計營收約 <b>{yi(tot)}美元</b>，是第一季（{yi(tot1)}）的 {fmt(der('圖1', '合計 26Q3 ÷ 26Q1', tot / tot1, '相除'), 1)} 倍。Anthropic 是一年前的 <b>{fmt(ant_x, 0)} 倍</b>；OpenAI 是 2025 年下半年平均單季的 {fmt(oai_x, 1)} 倍。第三季兩家都比第二季多近五成，<b>第四季初步分化</b>：Anthropic 年化營收 10 月一個月由 {yi(ant_rr0)}升到 {yi(ant_rr)}美元；OpenAI 11 月底約 {yi(oai_rr)}美元（約值），和兩個月前大致相同，比內部目標低近 {pct(oai_miss)}，11 月企業端只比 10 月多 {pct(oai_me)}。",
    line_chart(["20" + x for x in qv], [{"name": "Anthropic", "y": [x * 10 for x in ant], "label_pts": [2]}, {"name": "OpenAI", "y": [x and x * 10 for x in oai], "label_pts": [4]}], "億美元／季"),
    f"Anthropic 為公開說明書的季營收（雲端通路以總額認列）；OpenAI 為財務長受訪與媒體取得的公司數字（淨額認列），兩者不完全同口徑，合計只看量級。Anthropic 上半年有 {pct(ant_mkt)} 營收經雲端市集賣出；營收證明有人付錢，但看不出這些客戶自己賺不賺錢。OpenAI 2025 年沒有公布分季，所以圖上空白；倍數的分母是（2025 全年 − 上半年）÷ 2，上半年是媒體報導的約值。兩家「年化營收」的定義也不同，只比各自的方向；Anthropic 只有 10 月一個月，還沒有 11 月讀數。OpenAI「與兩個月前大致相同」和「11 月比 10 月多」來自兩則不同報導，前者是約值，不能相減。OpenAI 財務長稱第三季企業端是第二季的 {fmt(oai_eq, 0)} 倍，所以第四季的放慢只有兩個月資料。11 月數字來自媒體取得的內部文件：全公司比 10 月多 {pct(oai_m)}、消費端多 {pct(oai_mc)}；同一文件稱企業產品營收落後內部季度目標 {pct(oai_biz)}（季度尚未結束，產品範圍沒有定義）。Google 沒有單獨揭露 AI 營收，不在圖上。",
    "vendor_refs.csv 指向的 anthropic/data/inputs/src.csv、openai/data/inputs/src.csv；bridge_inputs.csv：BR_OaiH1_2025。"))

# ---------- 圖2 廣度
q = ["2024Q3", "2024Q4", "2025Q1", "2025Q2", "2025Q3", "2025Q4", "2026Q1", "2026Q2", "2026Q3", "2026Q4"]


def on_q(i, fig):
    p, v = series(i, fig)
    d = dict(zip(p, v))
    return [d.get(x) for x in q]


rps, gal, gald = on_q("E1_RPS_WORK", "圖2"), on_q("E1_GALLUP", "圖2"), on_q("E1_GALLUP_D", "圖2")
bt, btp, eu, eup, rp, rpp = (ival(i, "圖2", p) for i in ("E1_BTOS", "E1_EU", "E2_RAMP") for p in (False, True))
assert rps[-1] < rps[-2] < rps[-3] and gal[8] > gal[7] > gal[4], "圖2：兩個員工調查方向相反的說法要改"
allu, allp = ival("C1_RPS_ALL", "圖2"), ival("C1_RPS_ALL", "圖2", True)
assert allu >= allp, "圖2：整體使用率沒降的說法要改"
assert bt > btp and eu > eup and rp > rpp, "圖2：企業家數仍增加的說法要改"
cards.append(card("c2", "圖 2｜廣度", "採用 AI 的企業和員工還在增加嗎？",
    f"<b>企業家數還在快速增加</b>：歐盟一年從 {fmt(eup, 0)}% 升到 <b>{fmt(eu, 1)}%</b>，美國普查局從 {fmt(btp, 1)}% 升到 {fmt(bt, 1)}%，Ramp 客戶的付費率從 {fmt(rpp, 0)}% 升到 {fmt(rp, 0)}%。<b>員工端兩個調查方向相反</b>：聯準體系的調查從 {q[7]} 的 {fmt(rps[7], 0)}% 連兩季降到 {fmt(rps[-1], 0)}%；Gallup 到 2026 年 8 月仍升到 {fmt(gal[8], 0)}%，每天用的有 {fmt(gald[8], 0)}%。所以還不能說員工使用真的在退，但值得警覺。",
    line_chart(q, [{"name": "聯準：工作使用", "y": rps, "label_pts": [7]}, {"name": "Gallup：用過", "y": gal}, {"name": "Gallup：每天用", "y": gald}], "% 美國就業者"),
    f"聯準調查問「工作中是否使用生成式 AI」；同一調查裡，把私人用途也算進去的整體使用率沒有下降（上一季 {fmt(allp, 1)}%，這一季 {fmt(allu, 1)}%）；Gallup 的門檻是「一年至少幾次」且不限生成式，水準不能相比，只比方向。聯準調查的發布單位沒有說明下降原因，本頁也沒有取得抽樣誤差；Gallup 第四季尚未公布。企業端：普查局以家數計（小企業占多數），兩期都用 2025 年 11 月起的新問法；歐盟的 AI 不限生成式。",
    "timeseries.csv：E1_RPS_WORK、E1_GALLUP、E1_GALLUP_D；indicators.csv：E1_BTOS、E1_EU、E2_RAMP、C1_RPS_ALL。"))

# ---------- 圖3 深度
q3 = q[1:]
hrs, sav, hcm, scm = (on_q(i, "圖3")[1:] for i in ("E3_RPS_HRS", "R1_RPS_TS", "E3_RPS_HRS_CM", "R1_RPS_TS_CM"))
rat = der("圖3", "電腦與數學職業輔助工時 ÷ 全體（2026Q4）", hcm[-1] / hrs[-1], "相除")
assert hrs[-1] < hrs[-2] < hrs[-3] and sav[-1] < sav[-2] < sav[-3] and hcm[-1] > hcm[4] and scm[-1] < scm[4], "圖3：深度分化的說法要改"
assert hrs[0] < hrs[1] <= hrs[-1] < hrs[2] and max(hrs) == hrs[-3], "圖3：退回 2025 年初水準的說法要改"
cards.append(card("c3", "圖 3｜深度", "工作時間裡有多少真的在用 AI？",
    f"全體就業者由 AI 輔助的工時占比，由 {q3[0]} 的 {fmt(hrs[0], 1)}% 升到 {q3[-3]} 的 {fmt(hrs[-3], 1)}%，<b>再連兩季降到 {fmt(hrs[-1], 1)}%，退回 2025 年初的水準</b>；自估省下的工時也從 {fmt(sav[-3], 1)}% 降到 {fmt(sav[-1], 1)}%。寫程式為主的電腦與數學職業卻是 <b>{fmt(hcm[-1], 0)}%</b>（一年前 {fmt(hcm[4], 0)}%，上一季 {fmt(hcm[-2], 0)}%，波動大），是全體的 {fmt(rat, 1)} 倍。<b>使用深度集中在部分職業</b>，但即使是這群人，自估省下的工時一年也沒有增加（{fmt(scm[4], 1)}%→{fmt(scm[-1], 1)}%）。",
    line_chart([x[2:] for x in q3], [{"name": "電腦與數學：輔助", "y": hcm, "label_pts": [6]}, {"name": "全體：輔助", "y": hrs, "label_pts": [6]}, {"name": "電腦與數學：節省", "y": scm}, {"name": "全體：節省", "y": sav, "label_pts": [6]}], "% 總工時"),
    "來源是聯準體系的即時人口調查（美國），受訪者自填時數；節省工時是受訪者自估，不是實測產出。電腦與數學職業的樣本較小，單季上下可達四個百分點，不要只看一季。代理程式自己跑的工作不算人的工時，所以這張圖看不到完全自動化的用量。",
    "timeseries.csv：E3_RPS_HRS、R1_RPS_TS、E3_RPS_HRS_CM、R1_RPS_TS_CM。"))

# ---------- 圖4 一年倍數
tokx = der("圖4", "Google 全產品 token 一年倍數", br("BR_GoogleTok", "圖4") / br("BR_GoogleTokPrev", "圖4", "Google 全產品 token，一年前"), "2026-05 ÷ 2025-05")
menx = der("圖4", "Menlo 企業 AI 支出倍數", br("BR_Menlo", "圖4") / br("BR_MenloPrev", "圖4", "企業 AI 部署支出，前一年"), "2026-09 年化 ÷ 2025 全年")
_bk = {(r["id"], r["季末"]): float(r["值"]) for r in rd("ai_rev_basket.csv")}
adx = der("圖4", "Adobe AI-first ARR 一年倍數", _bk[("B_ADBE_AIF", "2026-08")] / _bk[("B_ADBE_AIF", "2025-08")], "ai_rev_basket.csv B_ADBE_AIF 2026-08 ÷ 2025-08（兩期都是下限）")
yr = lambda lab, a, b, how: (lab, der("圖4", lab, a / b, how))
items = [("Anthropic 營收", ant_x), ("Google 處理的 token", tokx), ("企業 AI 支出（Menlo 估）", menx), ("Adobe AI 產品 ARR", adx), ("OpenAI 營收", oai_x),
         yr("歐盟企業使用率", eu, eup, "2026 ÷ 2025"), yr("美國企業使用率", bt, btp, "2026-11 ÷ 一年前"), yr("Ramp 企業付費率", rp, rpp, "2026-11 ÷ 2025-11"),
         yr("員工使用率（Gallup）", gal[8], gal[4], "2026Q3 ÷ 2025Q3"), yr("每天使用的員工（Gallup）", gald[8], gald[4], "2026Q3 ÷ 2025Q3"), yr("員工使用率（聯準）", rps[-1], rps[5], "2026Q4 ÷ 2025Q4"), yr("AI 輔助工時（聯準）", hrs[-1], hrs[4], "2026Q4 ÷ 2025Q4")]
items.sort(key=lambda x: -x[1])
d4 = dict(items)
antnrr, a5, a2, a100 = (vr(k, "圖4") for k in ("VR_ANT_NRR", "VR_ANT_TOP5", "VR_ANT_TOP2_25", "VR_ANT_100K"))
broad = [d4[k] for k in ("歐盟企業使用率", "美國企業使用率", "Ramp 企業付費率")]
assert a5 < a2 + 0.05 and 1.25 < min(broad) and max(broad) < 1.7, "圖4：客戶集中度或企業家數增幅的說法要改"
grow = f"{fmt(min(broad), 1)}–{fmt(max(broad), 1)} 倍"
assert antnrr > 5, "圖4：老客戶加碼的說法要改"
assert ant_x > tokx > menx > oai_x > max(d4["歐盟企業使用率"], d4["美國企業使用率"], d4["Ramp 企業付費率"]) and d4["AI 輔助工時（聯準）"] < 1, "圖4：金額快於人數的說法要改"
cards.append(card("c4", "圖 4｜速度", "錢、用量、使用者，哪個長得快？",
    f"<b>使用或付費買 AI 的企業比例是一年前的 {grow}，付出的金額和用量卻是好幾倍</b>。Anthropic 營收是一年前的 {fmt(ant_x, 0)} 倍，Google 的 token 用量是 {fmt(tokx, 1)} 倍，企業 AI 支出估計是 {fmt(menx, 1)} 倍。推論：<b>Anthropic 的成長主要來自已經在用的客戶加碼</b>，老客戶一年後付費約是原來的 {fmt(antnrr, 0)} 倍；OpenAI 只有 {fmt(oai_x, 1)} 倍，又沒有公布這個數字，<b>看不出來</b>。Anthropic 加碼的不只幾家大戶：前五大客戶占營收 {pct(a5)}，一年付 10 萬美元以上的客戶超過 {fmt(a100, 0)} 家。",
    hbar_chart(items, "倍（一年）", ref=(1, "1＝沒有成長")),
    f"各項期間不完全相同：Anthropic 為第三季對第三季；OpenAI 為第三季對 2025 年下半年平均單季，會低估一年倍數；Menlo 為 2026 年 9 月年化對原文所稱的「2025 年」（沒寫是全年或年化）；Google token 為 2026 年 5 月對 2025 年 5 月，含免費與搜尋摘要，不能直接換成付費用量。Anthropic 老客戶倍數是公開說明書的淨營收留存率（2026 年 9 月底；第二來源整理稱不含 Pro、Max 個人訂閱）；它 2025 年前兩大客戶就占 {pct(a2)}，所以集中度沒有明顯上升。老客戶倍數只有 Anthropic 一家有揭露，也可能含從其他模型商轉來的用量，不能代表整個市場。員工調查只有美國，營收是全球，而且代理程式自己跑的用量不會出現在員工工時裡。ARR 是年化經常性營收。這些是不同公司的數字，<b>不能相除推出單價</b>；token 單價請看 Tokenomics。",
    "圖 1–3 的數字；bridge_inputs.csv：BR_GoogleTok、BR_Menlo；ai_rev_basket.csv：B_ADBE_AIF；indicators.csv 值與前值。"))

# ---------- 圖5 打平條件
wage = br("BR_Wage", "圖5")
V = der("圖5", "節省工時的薪資價值（2026Q3，與支出同期）", sav[-2] / 100 * wage, "2026Q3 節省工時占比 × 美國薪資總額")
V4 = der("圖5", "節省工時的薪資價值（2026Q4）", sav[-1] / 100 * wage, "2026Q4 節省工時占比 × 美國薪資總額")
V0 = der("圖5", "節省工時的薪資價值（2025Q4 的占比）", sav[4] / 100 * wage, "2025Q4 節省工時占比 × 同一薪資總額")
men, menp, mapp, kk = br("BR_Menlo", "圖5"), br("BR_MenloPrev", "圖5"), br("BR_MenloApp", "圖5"), br("BR_IndirectK", "圖5")
ant_e, oai_e = vr("VR_ANT_ENT", "圖5"), vr("VR_OAI_ENT", "圖5")
ent = der("圖5", "兩家模型商企業端年化營收", 4 * (ant[-1] * ant_e + oai[-1] * oai_e), "Σ 2026Q3 季營收 × 4 × 企業占比")
be = lambda lab, a, b, how: (lab, der("圖5", "打平門檻 %：" + lab, a / b * 100, how))
b0, b1, b2, b3, b4, b5 = (be("一年前（2025 年支出）", menp, V0, "Menlo 2025 ÷ 2025Q4 占比的價值"), be("只算兩家模型商企業端", ent, V, "兩家企業端年化營收 ÷ 2026Q3 價值"), be("只算應用層", mapp, V, "Menlo 應用層 ÷ 2026Q3 價值"),
    be("企業部署支出（Q3 省時）", men, V, "Menlo ÷ 2026Q3 價值"), be("企業部署支出（Q4 省時）", men, V4, "Menlo ÷ 2026Q4 價值"), be("加一倍導入成本（Q3，假設）", men * kk, V, "Menlo × 間接投入倍數 ÷ 2026Q3 價值"))
mdev = br("BR_MenloDev", "圖5")
b6 = be("加一倍導入成本（Q4，假設）", men * kk, V4, "Menlo × 間接投入倍數 ÷ 2026Q4 價值")
assert b6[1] > b5[1] > 100, "圖5：加計導入成本的說法要改"
assert b0[1] < 20 and 50 < b3[1] < b4[1] < 100 < b5[1] and abs(sav[-2] / sav[4] - 1) < 0.1, "圖5：打平門檻的說法要改"
shq = der("圖5", "85% 端升幅中來自省時下降的比例", (b4[1] - men / V0 * 100) / (b4[1] - b0[1]), "（Q4 門檻 − 只換支出的門檻）÷（Q4 門檻 − 一年前門檻）")
b0q3 = der("圖5", "一年前門檻，改用 2025Q3 省時 %", menp / (sav[3] / 100 * wage) * 100, "Menlo 2025 ÷ 2025Q3 占比的價值")
assert 0.15 < shq < 0.35, "圖5：升幅來源的說法要改"
rng = f"{fmt(b3[1], 0)}–{fmt(b4[1], 0)}%"
cards.append(card("c5", "圖 5｜回報", "企業花在 AI 的錢，要省下多少工時才打平？",
    f"把員工自估省下的工時按平均薪資折算，一年約值 {yi(V4)}到 {yi(V)}美元；企業部署 AI 的支出估計 {yi(men)}美元。所以<b>省下的工時要有 {rng} 真的變成產出或少付的薪水，才剛好打平</b>；一年前約 {fmt(b0[1], 0)}%。門檻升高主要因為支出變成 {fmt(menx, 1)} 倍；{fmt(b4[1], 0)}% 那一端另有約 {fmt(shq * 100, 0)}% 的升幅來自最新一季自估省時下降（一年前 {fmt(sav[4], 1)}%，現在 {fmt(sav[-1], 1)}%）。若導入成本和 AI 支出一樣多（假設），門檻就是 {fmt(b5[1], 0)}–{fmt(b6[1], 0)}%，全部變現也不夠。<b>這不是「AI 不划算」的證明</b>：營收增加、品質與代理程式自己完成的工作都沒算進去。",
    hbar_chart([b0, b1, b2, b3, b4, b5, b6], "% 省下的工時必須變現的比例", ref=(100, "100%＝全部變現才打平"), colors=[GRAY, C[0], C[0], C[1], C[1], C[7], C[7]]),
    f"打平門檻＝AI 支出 ÷（節省工時占比 × 美國薪資總額 {yi(wage)}美元，2026 年第二季年率；一年前也用同一薪資）。支出是 2026 年 9 月的年化值，同期省時是第三季，第四季是最新讀數。有幾個輸入會讓門檻偏高：(1) Menlo 沒有寫明支出是美國還是全球，若含海外，用美國薪資當分母會高估；(2) 用 AI 較多的職業薪資通常高於平均，也沒計入福利；(3) 支出含基礎設施，嵌在產品裡的用量不一定替員工省工時。會讓門檻偏低的是沒算導入成本（圖上「加一倍」是假設，沒有實證）。Menlo 另列的 {yi(mdev)}美元是訓練模型的算力與資料，主要是模型商等開發者的成本（原文沒列出付款者），要靠賣模型回收；使用端付的錢已經包含一部分，加進來會重複計算，所以不計入。區間兩端只差一季的調查讀數，可見數字很不穩。一年前的門檻若改用 2025 年第三季省時是 {fmt(b0q3, 0)}%；Menlo 也沒寫 2025 年的金額是全年或年化。節省工時是自估。「真的變現的比例」沒有公開量測，所以本頁只給門檻，不給回報倍數。",
    "timeseries.csv：R1_RPS_TS；bridge_inputs.csv：BR_Wage、BR_Menlo、BR_MenloPrev、BR_MenloApp、BR_IndirectK；模型商營收同圖 1。"))

# ---------- 表1 錢集中在哪
rm, r10, r1 = br("BR_RampMed", "表1"), br("BR_RampTop10", "表1"), br("BR_RampTop1", "表1")
cod, nat, natp, lab3 = br("BR_MenloCoding", "表1"), br("BR_MenloNative", "表1"), br("BR_MenloNativePrev", "表1"), br("BR_MenloLabs", "表1")
cods = der("表1", "寫程式占應用層支出 %", cod / mapp * 100, "BR_MenloCoding ÷ BR_MenloApp")
rx = der("表1", "前 1% ÷ 中位數", r1 / rm, "相除")
rsh, rshp = br("BR_RampShare", "表1"), br("BR_RampSharePrev", "表1")
assert rsh > rshp, "表1：AI 支出占比上升的說法要改"
ent_rr = der("表1", "兩家企業端（最新年化值）", ant_rr * vr("VR_ANT_ENT", "表1") + oai_rr * vr("VR_OAI_ENT", "表1"), "年化營收 × 企業占比")
topm = der("表1", "前 1% 企業支出月變動 %", (r1 / br("BR_RampTop1Prev", "表1") - 1) * 100, "2026-11 ÷ 2026-10 − 1")
assert topm < -2, "表1：前 1% 縮減的說法要改"
assert lab3 > ent_rr > ent and nat > natp and cods > 40, "表1：集中或對帳的說法要改"
IP = tag("Interested-party")
cards.append(card("t1", "表 1｜集中度", "企業的 AI 支出集中在誰身上？",
    f"<b>集中在寫程式與 AI 原生業者，而且各企業用得深淺差很大</b>。寫程式占應用層支出 {fmt(cods, 0)}%；應用層的錢有 {fmt(nat, 0)}% 由 AI 原生業者（含模型商自家產品）拿走。已付費買 AI 的企業裡，中位數每名員工每月只花 {fmt(rm, 0)} 美元，前 1% 是 {fmt(r1, 0)} 美元。最近的訊號不一致：11 月前 1% 的每人支出比 10 月少 {fmt(-topm, 0)}%，但 AI 占企業支出由 {fmt(rshp, 1)}% 升到 {fmt(rsh, 1)}%。",
    table(["項目", "讀數", "對照", "來源性質"], [
        ["每名員工每月 AI 支出：中位數企業（Ramp，有付費者）", f"{fmt(rm, 2)} 美元", "—", IP], ["同上：前 10% 企業", f"{fmt(r10, 0)} 美元", f"中位數的 {fmt(der('表1', '前 10% ÷ 中位數', r10 / rm, '相除'), 0)} 倍", IP], ["同上：前 1% 企業", f"{fmt(r1, 0)} 美元", f"中位數的 {fmt(rx, 0)} 倍", IP],
        ["寫程式占應用層支出（Menlo）", f"{fmt(cods, 0)}%", f"{yi(cod)}／{yi(mapp)}美元", IP], ["AI 原生業者占應用層支出（Menlo）", f"{fmt(nat, 0)}%", f"前一年 {fmt(natp, 0)}%", IP],
        ["三家模型商的企業收入（Menlo 估，含 Google）", f"{yi(lab3)}美元", f"由 Anthropic、OpenAI 兩家營收推算：約 {yi(ent)}–{yi(ent_rr)}美元", IP]], num_from=1),
    f"Menlo 的三家含 Google，下方推算只有兩家，而且兩家的企業占比是約數（Anthropic 用 2025 年 10 月媒體報導的 {pct(ant_e)}，OpenAI 用財務長說的 {pct(oai_e)}），所以<b>不能據此判斷 Menlo 是否高估</b>。Menlo 是 Anthropic 的股東，也投資 AI 原生公司，立場偏向看好這一群。Ramp 只含自己的客戶；前 10%、前 1% 是該組企業的中位數，只說明每人花費的深淺，不代表總額集中在這些公司；Ramp 自己說過往年 11、12 月也有季節性下滑。",
    "bridge_inputs.csv：BR_Ramp*、BR_Menlo*；模型商營收同圖 1。"))

# ---------- 表2 既有公司的 AI 營收
BK = rd("ai_rev_basket.csv")
MONEY = ("十億美元", "十億人民幣")
bycomp = {}
for r in BK:
    if r["納入彙總"] == "是" and r["單位"] in MONEY and num(r["分母值"]) and r["分母單位"] == r["單位"]:
        if r["company"] not in bycomp or r["季末"] >= bycomp[r["company"]]["季末"]:
            bycomp[r["company"]] = r
share = sorted(((c, der("表2", f"{c} AI營收占比 %（{r['指標']}，{r['季末']}）", float(r["值"]) / float(r["分母值"]) * 100, f"ai_rev_basket.csv {r['id']} 值 ÷ 分母值"), r) for c, r in bycomp.items()), key=lambda x: -x[1])
ns = [x for x in share if x[2]["同源"] == "否"]
med = der("表2", "非同源公司占比中位數 %", statistics.median([x[1] for x in ns]), "非同源各家占比的中位數")
old = [x for x in ns if x[2]["季末"] <= "2025-12"]
medn = der("表2", "同上，剔除逾一年未更新者 %", statistics.median([x[1] for x in ns if x not in old]), "剔除季末在 2025-12 以前的公司")
medk = der("表2", "同上，再剔除快手（廣告平台）%", statistics.median([x[1] for x in ns if x not in old and "快手" not in x[0]]), "剔除過期者與快手")
tri = der("表2", "Thomson Reuters 含生成式 AI 產品占合約值 %", _bk[("B_TRI_ACV", "2026-09")], "ai_rev_basket.csv B_TRI_ACV")
assert med < 10 and medk < 10 and medn < 10 and ns[0][1] > 10, "表2：個位數的說法要改"
nm = lambda c: c.split(" ")[0]
cards.append(card("t2", "表 2｜既有公司", "既有的上市公司，AI 帶來多少營收？",
    f"有揭露的 {len(ns)} 家（不含微軟），AI 營收占比中位數<b>至少 {fmt(med, 1)}%</b>（多家只說「超過」），剔除一年沒更新的是 {fmt(medn, 1)}%，再剔除本業是廣告的快手是 {fmt(medk, 1)}%；最高是{nm(ns[0][0])}的 {fmt(ns[0][1], 0)}%。<b>既有公司目前分到的不多，但這不等於 AI 應用沒有營收</b>：應用層支出估計一年從 {yi(br('BR_MenloAppPrev', '表2'))}增到 {yi(mapp)}美元，大部分由 AI 原生業者拿走（表 1）。",
    table(["公司", "揭露的指標", "季末", "AI 營收", "分母", "占比", "來源性質"], [[esc(c) + ("（同時是模型與算力供應方）" if r["同源"] == "是" else ""), esc(r["指標"]), r["季末"] + ("（逾一年未更新）" if (c, v, r) in old else ""), ("≥ " if "下限" in r["口徑備註"] and "非下限" not in r["口徑備註"] else "") + f"{r['值']} {r['單位']}", f"{fmt(float(r['分母值']), 1)} {r['單位']}", ("≥ " if "下限" in r["口徑備註"] and "非下限" not in r["口徑備註"] else "") + fmt(v, 1) + "%", tag(r["標記"])] for c, v, r in share], num_from=3),
    f"只有願意揭露的公司才在表上，成績差的通常不講，所以中位數不代表整個軟體業。各家自己定義「AI 營收」，寬窄不一：塔塔含協助客戶導入 AI 的專案；Salesforce 2026 年 7 月起放寬口徑。「≥」表示公司只說「超過」。Adobe 在 2026 年 12 月改報全年 AI 營收，與先前的年化值不能相接，所以仍列最後一次年化值。分母是最接近的營收口徑（訂閱年化、當季或全年）。Thomson Reuters（含 AI 功能的產品占合約值 {fmt(tri, 0)}%）是把既有產品整筆算入，美圖本業就是 AI 應用，兩家不列入。",
    "ai_rev_basket.csv：納入彙總＝是、單位為金額且有分母的列；每家取最新一次揭露。"))

# ---------- 表3 淨留存率
NRR = rd("subst_nrr.csv")
RISK = {r["公司"]: r for r in rd("subst_risk.csv")}
g = {}
for r in NRR:
    g.setdefault(r["公司"], {})[r["期末日"]] = r
rows, nl = [], {}
for c, d in g.items():
    ks = sorted(d)
    last = d[ks[-1]]
    y, m = ks[-1].split("-")
    tgt = [k for k in ks if k <= f"{int(y) - 1}-12" and k != ks[-1]]
    pv = d[tgt[-1]] if tgt else None
    a = der("表3", f"{c} 淨留存率 {last['期末日']}", float(last["淨留存率"]), "subst_nrr.csv")
    b = der("表3", f"{c} 淨留存率 {pv['期末日']}", float(pv["淨留存率"]), "subst_nrr.csv") if pv else None
    nl[c] = (a, b)
    if c == "Datadog":  # 公司只口頭說「low 120s」，121 是代表值，不當揭露值顯示
        rows.append((a, [c, last["期末日"], "120% 出頭（口頭）", f"{fmt(b, 1)}%（{pv['期末日']}）", "—", tag(last["標記"])]))
        continue
    rows.append((a, [c, last["期末日"], fmt(a, 1) + "%", f"{fmt(b, 1)}%（{pv['期末日']}）" if pv else "—", f"{a - b:+.1f}" if pv else "—", tag(last["標記"])]))
rows = [x[1] for x in sorted(rows, key=lambda x: -x[0])]
hs = nl["HubSpot"]
n3 = len(rows)
low = [c for c in nl if c in RISK and RISK[c]["等級"] == "低"]
assert len([c for c in nl if c in RISK and RISK[c]["等級"] != "低"]) == 0, "表3：樣本全屬低風險的說法要改"
TX = rd("subst_nrr_text.csv")
rows += [[r["公司"], r["期末日"], esc(r["揭露原文大意"]), "—", "—", tag(r["標記"])] for r in TX]
assert sorted(v[0] for v in nl.values())[1] >= 115 and min(v[0] for v in nl.values()) == hs[0] and 100 <= hs[0] < hs[1] and nl["Snowflake"][0] > nl["Snowflake"][1], "表3：HubSpot 最低且未跌破 100% 的說法要改"
cards.append(card("t3", "表 3｜替代證據之一", "老客戶花在既有軟體的錢，變少了嗎？",
    f"淨留存率超過 100% 代表老客戶今年付得比去年多。有數字的 {n3} 家都還在 100% 以上，最弱的是按席位計價的 HubSpot，最新 {fmt(hs[0], 1)}%（2025 年底 {fmt(hs[1], 1)}%）。<b>但這張表的檢驗力很弱</b>：願意公布的多是資安與用量計價公司，在表 5 的評分裡全部屬於低風險；最可能受影響的 Salesforce、Adobe 不公布，ServiceNow、Workday 只給續約率。所以只能說「有公布的公司還沒看到老客戶縮減」。",
    table(["公司", "最新期末", "最新", "前一年度可比值", "變動（百分點）", "來源性質"], rows, num_from=2),
    "各公司定義不同，只比自己的方向。HubSpot 最新值來自轉述法說的第二來源，是單季值，前期是全年值，相減只看方向；Datadog 只口頭說「120% 出頭」，不算變動。HubSpot 的下滑主要發生在 2022–2024 年，早於企業大量採用 AI，不能直接歸因給 AI。",
    "subst_nrr.csv、subst_nrr_text.csv（文字揭露）。"))

# ---------- 表4 IT 服務
ITS = rd("subst_it.csv")
rows, prev, chg = [], {}, {}
for r in ITS:
    emp = float(r["員工數"]) * (1000 if r["員工單位"] == "千人" else 1)
    rev = float(r["營收"]) * {"千美元": 1e-6, "百萬美元": 1e-3, "百萬日圓": 1e-3}[r["營收單位"]]
    cur = "十億美元" if "美元" in r["營收單位"] else "十億日圓"
    der("表4", f"{r['公司']} {r['期間']} 員工數", emp, "subst_it.csv"); der("表4", f"{r['公司']} {r['期間']} 營收（{cur}）", rev, "subst_it.csv")
    e = v = None
    if r["可比前期"] == "是" and r["公司"] in prev:
        v = der("表4", f"{r['公司']} {r['期間']} 營收年增 %", (rev / prev[r["公司"]][0] - 1) * 100, "相鄰兩年"); e = der("表4", f"{r['公司']} {r['期間']} 人數年增 %", (emp / prev[r["公司"]][1] - 1) * 100, "相鄰兩年")
        chg[(r["公司"], r["期間"])] = (v, e)
    prev[r["公司"]] = (rev, emp)
    if e is not None:
        rows.append([r["公司"], r["期間"] + f"（{r['期末日']}）", f"{fmt(emp / 1000, 0)}", f"{fmt(rev, 1)} {cur}", f"{v:+.1f}%", f"{e:+.1f}%", f"{((1 + v / 100) / (1 + e / 100) - 1) * 100:+.1f}%"])
        der("表4", f"{r['公司']} {r['期間']} 人均營收年增 %", ((1 + v / 100) / (1 + e / 100) - 1) * 100, "(1＋營收年增) ÷ (1＋人數年增) − 1")
tp9, tpq, tpx, tgl, tgh, cn, cnp = (br(k, "表4") for k in ("BR_TP_LFL9M", "BR_TP_LFLQ3", "BR_TP_LFLQ3X", "BR_TP_GuideLo", "BR_TP_GuideHi", "BR_Canary", "BR_CanaryPrev"))
assert tp9 < 0 and tpq < 0 < tpx and cn > cnp, "表4：客服外包或年輕就業的說法要改"
ct4 = chg[("Cognizant", "FY2024")]
assert ct4[0] > 0 > ct4[1], "表4：Cognizant 2024 的說法要改"
ac, ct, tc = chg[("Accenture", "FY2026")], chg[("Cognizant", "FY2025")], chg[("塔塔顧問 TCS", "FY2026")]
assert ac[1] > 0 and ct[1] > 0 and tc[1] < 0 and tc[0] < 0, "表4：兩家增、一家減的說法要改"
cards.append(card("t4", "表 4｜替代證據之二", "靠人力賺錢的服務公司，開始用更少的人嗎？",
    f"<b>IT 服務三家方向不一致，但其他地方已有局部跡象</b>。Accenture 最新一年人數增加 {fmt(ac[1], 1)}%、Cognizant 增加 {fmt(ct[1], 1)}%；塔塔人數<b>減少 {fmt(-tc[1], 1)}%</b>，美元營收也少 {fmt(-tc[0], 1)}%。塔塔的樣子和「AI 替代人力」相容，也和「客戶需求疲弱」相容。<b>局部跡象有兩個</b>：外包商 Teleperformance 第三季營收年減 {fmt(-tpq, 1)}%，但剔除內容審核後是成長 {fmt(tpx, 1)}%，公司說內容審核下滑來自「加速自動化」與轉往低成本地區，一般客服還沒有萎縮；美國 22–25 歲、在 AI 高暴露職業的就業，比應有水準低約 {fmt(cn, 0)}%（一年前 {fmt(cnp, 0)}%），但還不能歸因給 AI。",
    table(["公司", "財年（期末）", "員工（千人）", "營收", "營收年增", "人數年增", "人均營收年增"], rows, num_from=2),
    f"只列與前一年可比的年度。Cognizant 2023、2024 年人數也減少過，當時早於大規模採用 AI，可見人數下降不必然是 AI 造成；它 2024 年曾出現「營收增、人數減」（{ct4[0]:+.1f}%／{ct4[1]:+.1f}%），隔年人數又增加。要認定替代，至少要看到這種組合連續出現，而且不只一家。Teleperformance 的年增都是同口徑（排除匯率與併購）；前九月年減 {fmt(-tp9, 1)}%，全年指引下修到年減 {fmt(-tgh, 1)}% 至 {fmt(-tgl, 1)}%，公司在 2026-11-05 公告列的原因是內容審核加速下滑與「整體產業逆風」。年輕就業是史丹佛用薪資紀錄做的比較，基準是「與低暴露職業的同齡者同步」；作者聲明不是因果估計，也沒看到全經濟範圍的替代。富士通之後出售子公司、口徑改變，只有 2022 財年可比。塔塔 2026 年 4 到 9 月人數已回升；它的盧比營收同期仍成長，但那含匯率影響，所以本表用美元。",
    "subst_it.csv；bridge_inputs.csv：BR_TP_*、BR_Canary*。"))

# ---------- 表5 風險名單
RK = [r for r in RISK.values() if r["等級"] in ("高", "中高", "中")]
RK.sort(key=lambda r: (-float(r["分數"]), r["公司"]))
for r in RISK.values():
    der("表5", f"{r['公司']} 替代風險分數", float(r["分數"]), "subst_risk.csv 分數")
short = lambda t: esc(re.sub(r"^(服務公司條款|命題)：", "", re.split(r"；[a-z_]+/", t)[0])[:60].replace("Interested-party：媒體", "媒體說法"))
nh = sum(1 for r in RK if r["等級"] == "高")
yn = lambda x: "是" if x == "1" else "否"
cards.append(card("t5", "表 5｜觀察名單", "如果替代真的發生，哪些公司最先受影響？",
    f"已評分的 {len(RISK)} 家裡，{nh} 家風險高、{len(RK) - nh} 家中等，其餘低（不列）。風險高的不是 IT 服務就是創意軟體：<b>產品可以由模型直接做出來，又按人頭收費</b>。這是產業結構的判斷，不是已經發生的事；表 3、表 4 還不足以證實。",
    table(["公司", "等級", "產品會被模型直接取代", "按人頭計價", "握有記錄系統或專有資料", "判斷依據（節錄）"], [[esc(r["公司"]), r["等級"], yn(r["R1"]), yn(r["R2"]), yn(r["R3"]), short(r["R1依據"] if r["R1"] == "1" else r["R2依據"])] for r in RK], num_from=9),
    "分數＝前兩題各 1 分，握有記錄系統或專有資料則減 1 分；2 分為高、1 分為中。依據引自各公司研究檔。NEC、富士通、野村總研的「是」來自自訂規則（系統開發與維運屬於模型可以完成的工作），不是公司自己的證據；若要求公司層級證據，會降為中等。Accenture、Cognizant、Adobe 換一種判法也會降為中等，例如把「AI 輔助開發」不算取代、或只算客戶完全不再需要產品。HubSpot 按席位計價，但握有客戶資料，加減後列為低。塔塔、Teleperformance、Omnicom、Workday、Atlassian 等較晚建模的公司尚未照這套規則評分，不在名單上不代表風險低。這個分數不是評等，也不進個股目標價。",
    "subst_risk.csv。"))

assert max(ns, key=lambda x: x[1])[0] == ns[0][0]
lead = [f"<b>真的有人在付錢，而且金額很大</b>：Anthropic 與 OpenAI 第三季合計營收約 {yi(tot)}美元。第三季兩家都比第二季多近五成；第四季初步分化：Anthropic 10 月續升，OpenAI 11 月底年化約 {yi(oai_rr)}美元，和兩個月前差不多。資料只有一、兩個月。",
        f"<b>Anthropic 的成長主要靠既有客戶加碼，不只是普及</b>（推論）：使用或付費買 AI 的企業比例是一年前的 {grow}，它的老客戶付費卻變成約 {fmt(antnrr, 0)} 倍。OpenAI 沒有公布這個數字，看不出來。美國員工自填的 AI 工時占比則由 {fmt(hrs[-3], 1)}% 退到 {fmt(hrs[-1], 1)}%，回到 2025 年初的水準。",
        f"<b>划不划算還沒有證明，而且門檻比一年前高很多</b>：以自估省時計算，省下的工時要有 {rng} 變現才打平，一年前約 {fmt(b0[1], 0)}%。這個數字靠自估工時與一家創投的支出估計，只能看方向。",
        "<b>沒有大規模替代的一致證據，但已有局部跡象</b>：外包商 Teleperformance 的內容審核營收下滑，公司歸因於自動化與轉往低成本地區；年輕人在 AI 高暴露職業的就業落後，但還不能歸因給 AI。",
        "<b>最該追蹤</b>：(1) 模型商月營收，尤其 OpenAI 企業端是否重新加速；(2) Gallup 第四季是否也下降；(3) Anthropic 老客戶的加碼倍數；(4) 服務公司是否連續出現營收增、人數減。"]
tiles = [("兩家模型商單季營收", fmt(tot * 10, 0), "億美元", "2026 年第三季"), ("歐盟企業使用率", f"{fmt(eu, 1)}%", "", f"前一年 {fmt(eup, 0)}%"), ("AI 輔助工時占比（美國）", f"{fmt(hrs[-1], 1)}%", "", f"{q3[-3]} 為 {fmt(hrs[-3], 1)}%"), ("打平所需變現比例", rng, "", f"一年前約 {fmt(b0[1], 0)}%")]
navs = [("c1", "圖1 誰收到錢"), ("c2", "圖2 廣度"), ("c3", "圖3 深度"), ("c4", "圖4 速度"), ("c5", "圖5 打平條件"), ("t1", "表1 集中度"), ("t2", "表2 既有公司"), ("t3", "表3 留存率"), ("t4", "表4 IT服務"), ("t5", "表5 觀察名單")]
foot = "資料：software_ai/adoptonomics/data/ 的輸入 CSV，以及 Anthropic、OpenAI 個股模型的來源表（模型商營收）。圖、表與結論的數字由程式讀出或依登錄算式計算。「利害關係人說法」指公司自己公布，或由有利害關係者估計的數字。各國個人使用率、token 層級校準等其他資料留在 CSV，沒有放上頁面。"
out = page("Adoptonomics｜AI 需求端：誰在付錢、用得多深、划不划算", "需求層（軟體與 AI 採用）。讀法：先看 5 張圖，再看 5 張表；每張下方可展開看算法與來源。", lead, tiles, cards, foot, navs, meta_line(P, [("Adoptonomics", os.path.basename(sorted(glob.glob(os.path.join(ROOT, "software_ai/adoptonomics/dist/*_Adoptonomics_v*.xlsx")))[-1]))]))
open(sys.argv[1], "w").write(out)
write_ledger(sys.argv[2])
print("ok", len(LEDGER))
