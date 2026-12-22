"""Adoptonomics 閱讀頁：AI 在軟體與網路服務端被用了多少、付了多少錢、誰被替代。
資料：company-models software_ai/adoptonomics/data/*.csv（底層輸入 CSV；比值由本程式照指標表的算式計算）。"""
import os
ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))  # repo 根目錄
import csv, glob, re, sys, statistics
from lib import *

P = "Adoptonomics"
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


# ---------- 圖1 觸及：各地多少人用過
REACH = [("C1_JP", "日本（20 歲以上，網路問卷）"), ("C1_RPS_NW", "美國（18–64 歲，工作以外）"), ("C1_PEW", "美國（成人，聊天機器人）"), ("C1_KR", "韓國"), ("C1_TW", "台灣"), ("C1_EU", "歐盟（16–74 歲，近三個月）"), ("C3_MSFT", "全球（15–64 歲，遙測推估）")]
reach = sorted(((lab, ival(i, "圖1")) for i, lab in REACH), key=lambda x: -x[1])
us_now, us_prev = ival("C1_PEW", "圖1"), ival("C1_PEW", "圖1", True)
ent_us, ent_eu = ival("E1_BTOS", "圖1"), ival("E1_EU", "圖1")
cards.append(card("c1", "圖 1｜觸及", "有多少人已經在用生成式 AI？",
    f"美、日、韓、台的個人使用率已到四到五成（歐盟較低，見圖）：美國成人 <b>{fmt(us_now, 0)}%</b>（{IND['C1_PEW']['前值期間']} 年為 {fmt(us_prev, 0)}%）、日本 {fmt(ival('C1_JP', '圖1'), 0)}%、韓國 {fmt(ival('C1_KR', '圖1'), 0)}%、台灣 {fmt(ival('C1_TW', '圖1'), 0)}%。企業端慢得多：美國企業使用率 <b>{fmt(ent_us, 0)}%</b>、歐盟 {fmt(ent_eu, 0)}%。<b>個人已經普及，企業才剛開始</b>，營收成長的空間在企業端與付費轉換。",
    hbar_chart(reach, "% 人口"),
    "各國調查的年齡範圍、問法（「用過」或「近三個月用過」）與調查方式不同，不能精確比較，只看量級。全球數字是 Microsoft 由遙測推估，口徑最窄。",
    "indicators.csv：C1_JP、C1_RPS_NW、C1_PEW、C1_KR、C1_TW、C1_EU、C3_MSFT、E1_BTOS、E1_EU 的值欄。"))

# ---------- 圖2 強度與回報：工時占比
q = ["2024Q4", "2025Q1", "2025Q2", "2025Q3", "2025Q4", "2026Q1", "2026Q2", "2026Q3"]
def on_q(i, fig):
    p, v = series(i, fig)
    d = dict(zip(p, v))
    return [d.get(x) for x in q]
hrs, sav = on_q("E3_RPS_HRS", "圖2"), on_q("R1_RPS_TS", "圖2")
hrs_cm, sav_cm = on_q("E3_RPS_HRS_CM", "圖2"), on_q("R1_RPS_TS_CM", "圖2")
cards.append(card("c2", "圖 2｜強度與回報", "工作時間裡有多少是 AI 輔助的？省下多少工時？",
    f"美國全體就業者 AI 輔助的工時占 <b>{fmt(hrs[-1], 1)}%</b>，省下的工時占 <b>{fmt(sav[-1], 1)}%</b>；電腦與數學職業分別是 {fmt(hrs_cm[-1], 1)}% 與 {fmt(sav_cm[-1], 1)}%，約為全體的兩倍。<b>全體的輔助工時占比一年來沒有上升</b>（{q[3]} 為 {fmt(hrs[3], 1)}%），節省工時占比只小幅上升：使用的人變多了，但每個人工作中用 AI 的時間還沒有跟著增加。這是「AI 帶來生產力」論點目前最弱的一環。",
    line_chart([x[2:] for x in q], [{"name": "電腦與數學職業：輔助工時", "y": hrs_cm}, {"name": "全體：輔助工時", "y": hrs, "label_pts": [7]}, {"name": "電腦與數學職業：節省工時", "y": sav_cm}, {"name": "全體：節省工時", "y": sav, "label_pts": [7]}], "% 總工時"),
    "來源是美國聯準會體系的即時人口調查（季度），問就業者上週工作中使用生成式 AI 的時數與自估節省的時數。節省工時是受訪者自估，偏主觀。全體序列在本資料檔自 2025 年第三季起登錄；缺值的季度圖上以直線相連。",
    "timeseries.csv：E3_RPS_HRS、R1_RPS_TS、E3_RPS_HRS_CM、R1_RPS_TS_CM。"))

# ---------- 圖3 金額：軟體公司 AI 營收占比
BK = rd("ai_rev_basket.csv")
latest = {}
for r in BK:
    if r["納入彙總"] != "是" or r["單位"] != "十億美元" or not num(r["分母值"]):
        continue
    latest[r["id"]] = r
bycomp = {}
for r in latest.values():
    if r["company"] not in bycomp or r["季末"] > bycomp[r["company"]]["季末"]:
        bycomp[r["company"]] = r
share = []
for c, r in bycomp.items():
    v = float(r["值"]) / float(r["分母值"]) * 100
    reg(P, "圖3", f"{c} AI營收占比 %（{r['指標']}，{r['季末']}）", v, f"ai_rev_basket.csv {r['id']} 值 ÷ 分母值")
    share.append((f"{c}（{r['季末']}）", v, r))
share.sort(key=lambda x: -x[1])
non_same = [v for _, v, r in share if r["同源"] == "否"]
med = statistics.median(non_same)
reg(P, "圖3", "非同源公司中位數 %", med, "上列非同源公司占比的中位數")
crm = [r for r in BK if r["id"] == "B_CRM_AF"]
crm_last = bycomp["Salesforce"]
top_ns = next((l, v) for l, v, r in share if r["同源"] == "否")
cards.append(card("c3", "圖 3｜金額（主指標）", "軟體公司的營收裡，AI 產品已經占多少？",
    f"扣掉 Microsoft（它同時是模型供應方），有揭露的軟體與服務公司 AI 相關營收占比中位數只有 <b>{fmt(med, 1)}%</b>；其中最高的是 {top_ns[0].split('（')[0]} 的 {fmt(top_ns[1], 1)}%。金額仍小但成長很快：Salesforce 的 Agentforce 年化營收（同一口徑）從 {crm[0]['季末']} 的 {crm[0]['值']} 增到 {crm[-1]['季末']} 的 {crm[-1]['值']} 十億美元；{crm_last['季末']} 起公司改用較寬的口徑（{crm_last['值']} 十億美元），與前面不能相接，圖上與中位數用的是這個最新口徑。<b>AI 對應用層公司還是「個位數百分比」的生意</b>，算力投資的回收目前主要不在這一層。",
    hbar_chart([(l, v) for l, v, _ in share], "% 對應營收（分母見表 3）", colors=[GRAY if r["同源"] == "是" else C[0] for _, _, r in share]),
    "分子是各公司自己定義並揭露的 AI 年化經常性營收、合約值或當季營收，分母是各公司最接近的營收口徑（訂閱營收年化、總年化經常性營收或當季營收，見表 3），所以橫軸是「占對應營收的百分比」，不是嚴格的占公司總營收。各家定義寬窄不一（灰色的 Microsoft 沒有揭露口徑細節，且與模型供應方同源），全部是公司自揭數字。每家取最新一次揭露。",
    "ai_rev_basket.csv：納入彙總＝是、單位為十億美元且有分母的列；每家取季末最新一列。"))

# ---------- 圖4 token 用量
gp, gv = series("UP_GOOGLE_TOK", "圖4")
ora, orp = ival("E8_OR_AGENT", "圖4"), ival("E8_OR_AGENT", "圖4", True)
cards.append(card("c4", "圖 4｜用量", "token 用量成長有多快？",
    f"Google 全產品每月處理的 token 從 {gp[0]} 的 {fmt(gv[0], 1)} 兆增加到 {gp[-1]} 的 <b>{fmt(gv[-1], 0)} 兆</b>，兩年約 <b>{fmt(gv[-1] / gv[0], 0)} 倍</b>（縱軸是對數刻度）。另一個先行訊號：OpenRouter 平台上由代理人程式產生的 token 占比一年內從 {fmt(orp, 0)}% 升到 <b>{fmt(ora, 0)}%</b>。<b>用量的成長遠快於使用人數與營收</b>：每個使用者（與代理人）耗用的 token 暴增；營收沒有同步放大，推論是單價同時大跌（本層沒有單價資料）。",
    line_chart(gp, [{"name": "Google 每月 token", "y": gv, "label_pts": list(range(len(gv)))}], "兆 token／月（對數）", log=True),
    "Google 的數字是公司在發表會上自揭的全產品合計（媒體報導），未經校準，不能直接換算成付費需求。OpenRouter 是單一平台的樣本。",
    "timeseries.csv：UP_GOOGLE_TOK；indicators.csv：E8_OR_AGENT 值與前值。"))

# ---------- 圖5 淨留存率
NRR = rd("subst_nrr.csv")
def nrr_year(c):
    d = {}
    for r in NRR:
        if r["公司"] == c:
            d[r["期末日"][:4]] = reg(P, "圖5", f"{c} 淨留存率 {r['期末日']}", float(r["淨留存率"]), "subst_nrr.csv")
    return d
yrs = ["2022", "2023", "2024", "2025", "2026"]
sn, hs, cs = nrr_year("Snowflake"), nrr_year("HubSpot"), nrr_year("CrowdStrike")
assert hs["2026"] == min(hs.values()) and hs["2026"] < hs["2025"] and hs["2026"] > 100, "圖5：HubSpot 最新值不再是序列最低或已跌破 100%，重點句要改"
assert sn["2026"] >= sn["2025"], "圖5：Snowflake 不再止穩，重點句要改"
ser5 = [{"name": "Snowflake", "y": [sn.get(y) for y in yrs]}, {"name": "CrowdStrike", "y": [cs.get(y) for y in yrs]}, {"name": "HubSpot", "y": [hs.get(y) for y in yrs]}]
cards.append(card("c5", "圖 5｜替代與侵蝕", "既有軟體公司的老客戶，花的錢是變多還是變少？",
    f"淨留存率高於 100% 代表老客戶年年加碼。Snowflake 從 2022 年的 {fmt(sn['2022'], 0)}% 降到 2025 年的 {fmt(sn['2025'], 0)}%，最新為 {fmt(sn['2026'], 0)}%，已止穩；按席位計價的 HubSpot 從 2022 年的 {fmt(hs['2022'], 1)}%（舊口徑）降到 2024 年的 {fmt(hs['2024'], 1)}%，2025 年回到 {fmt(hs['2025'], 1)}%，最新一季又降到 <b>{fmt(hs['2026'], 1)}%</b>，是這條序列的最低點，離 100% 只差 {fmt(hs['2026'] - 100, 1)} 個百分點。<b>下滑主要發生在 2022–2024 年，比生成式 AI 普及還早（原因本資料沒有拆解）；之後按用量計價的 Snowflake 止穩，但按席位計價的 HubSpot 再創新低，是目前最接近「被 AI 替代」訊號的讀數</b>。若按人頭計價的公司留存率跌破 100%，才是實證；現在還沒有。",
    line_chart(yrs, ser5, "% 淨留存率", ref=(100, "100%＝老客戶支出持平"), ymin=90),
    "淨留存率＝同一批客戶今年的經常性營收 ÷ 去年，各公司定義略有不同。橫軸是財報期末所在的曆年（同一年有多筆時取最後一筆；期末在 1 月的財年會落在該曆年）。HubSpot 的 2026 年值是第三季法說數字、由第二來源轉述，不是全年值，與前面各年的年度值不完全同口徑（資料檔另記公司預期 2026 全年比 2025 年約降 2 個百分點）；HubSpot 2022 年是舊口徑（含合作夥伴佣金），2023 年起是新口徑，兩段不能直接相接。計價方式（Snowflake 按用量、HubSpot 按席位與層級）取自 subst_risk.csv。",
    "subst_nrr.csv：Snowflake、CrowdStrike、HubSpot 各期。"))

# ---------- 表1 四層主指標
rows = []
for i, r in IND.items():
    if not r["角色"].startswith("主指標"):
        continue
    v, pv = ival(i, "表1"), ival(i, "表1", True)
    rows.append([f"{r['層']}｜{r['端']}", esc(r["定義"]), f"{fmt(v, 1)} {esc(r['單位'])}" if v is not None else "—", esc(r["期間"]),
                 (f"{fmt(pv, 1)}（{esc(r['前值期間'][:12])}）" if pv is not None else "—"), tag(r["標記"])])
cards.append(card("t1", "表 1｜四層主指標", "觸及、強度、金額、回報：每一層現在的讀數",
    "由上而下是一條漏斗：很多人用過（觸及）→ 用得多深（強度）→ 付了多少錢（金額）→ 帶來多少回報（回報）。目前上寬下窄：個人觸及已近五成，企業端的金額與回報仍是個位數百分比。消費端金額列的 Meta 是例外：那是既有廣告營收中已改用 AI 投放工具的部分，不是新增的 AI 營收。",
    table(["層｜端", "指標定義", "最新值", "期間", "前值", "來源性質"], rows, num_from=2),
    "只列指標表中角色為「主指標」的列。由兩個數字相除的指標，本頁依指標表登錄的算式用輸入表的值計算。",
    "indicators.csv（角色欄以「主指標」開頭者）、bridge_inputs.csv。"))

# ---------- 表2 速度
VEL = rd("velocity.csv")
BASK = rd("ai_rev_basket.csv")


def vref(ref, vid, which):
    """速度表的本期／前期是指向其他輸入表的指標：BR:名稱、TS:序列:期間、BAS:籃子:季末、IN:指標值、INP:指標前值。"""
    if not ref:
        return None, ""
    v = num(ref)
    if v is not None:
        return reg(P, "表2", f"{vid} {which}", v, "velocity.csv"), ""
    k, _, rest = ref.partition(":")
    if k == "BR":
        return reg(P, "表2", f"{vid} {which}", float(BR[rest]["值"]), f"bridge_inputs.csv {rest}"), BR[rest]["單位"]
    if k == "TS":
        i, _, per = rest.partition(":")
        m = [t for t in TS if t["id"] == i and t["期間"] == per]
        assert len(m) == 1, ref
        return reg(P, "表2", f"{vid} {which}", float(m[0]["值"]), f"timeseries.csv {i} {per}"), m[0]["單位"]
    if k == "BAS":
        i, _, per = rest.partition(":")
        m = [t for t in BASK if t["id"] == i and t["季末"] == per]
        assert len(m) == 1, ref
        return reg(P, "表2", f"{vid} {which}", float(m[0]["值"]), f"ai_rev_basket.csv {i} {per}"), m[0]["單位"]
    if k in ("IN", "INP"):
        return ev(IND[rest]["前值" if k == "INP" else "值"], "表2", f"{vid} {which}"), IND[rest]["單位"]
    raise ValueError(ref)


import statistics
rows, vel = [], []
for r in VEL:
    (a, ua), (b, ub) = vref(r["本期"], r["id"], "本期"), vref(r["前期"], r["id"], "前期")
    sh = lambda v, u, ym: "—" if v is None else f"{fmt(v, 2 if abs(v) < 100 else 0)} {u}（{ym}）"
    g = ann = None
    if a is not None and b:
        g = reg(P, "表2", f"{r['id']} 本期÷前期", a / b, "本期 ÷ 前期")
        (y1, m1), (y0, m0) = [map(int, r[k].split("-")[:2]) for k in ("本期年月", "前期年月")]
        mon = (y1 - y0) * 12 + (m1 - m0)
        ann = reg(P, "表2", f"{r['id']} 換算一年倍數", g ** (12 / mon), f"(本期÷前期)^(12÷{mon} 個月)")
        vel.append((ann, r["指標"], r["層"]))
    rows.append((ann or -1, [esc(r["指標"]), r["層"], sh(a, ua, r["本期年月"]), sh(b, ub or ua, r["前期年月"]),
                 (fmt(g, 2) + " 倍") if g else "—", (fmt(ann, 2) + " 倍") if ann else "—", tag(r["標記"])]))
rows = [x[1] for x in sorted(rows, key=lambda x: -x[0])]
vel.sort(reverse=True)
vmed = {}
for L in sorted({v[2] for v in vel}):
    xs = [v[0] for v in vel if v[2] == L]
    vmed[L] = reg(P, "表2", f"{L}層 換算一年倍數中位數（{len(xs)} 項）", statistics.median(xs), "表2 各列換算一年倍數的中位數")
order = sorted(vmed, key=lambda k: -vmed[k])
cards.append(card("t2", "表 2｜成長速度", "哪些指標成長最快？",
    f"換算成一年的倍數，最快的是「{vel[0][1]}」（{fmt(vel[0][0], 1)} 倍）與「{vel[1][1]}」（{fmt(vel[1][0], 1)} 倍），最慢的是「{vel[-1][1]}」（{fmt(vel[-1][0], 2)} 倍）。"
    f"依層取中位數：" + "、".join(f"{k} {fmt(vmed[k], 2)} 倍" for k in order) + "。<b>用量與花的錢成長遠快於使用人數，工時占比幾乎沒動</b>。注意強度、用量、回報各只有一兩項，中位數僅供參考。由此推論（不是直接量到的）：成長主要來自 token 耗用量（代理人與程式自動呼叫），不是更多人開始用，也不是每個人花更多工時在 AI 上。",
    table(["指標", "層", "本期（年月）", "前期（年月）", "本期 ÷ 前期", "換算成一年", "來源性質"], rows, num_from=2),
    "本期與前期的間隔各指標不同，所以另列「換算成一年」＝（本期 ÷ 前期）的（12 ÷ 間隔月數）次方，才能橫向比較。間隔短於一年的項目換算後會放大單季波動，請對照年月。本期與前期的數字依速度表登錄的指標，從 bridge_inputs、timeseries、ai_rev_basket、indicators 讀出。來源性質為 Interested-party 的是公司或業者自己公布的數字。",
    "velocity.csv、bridge_inputs.csv、timeseries.csv、ai_rev_basket.csv、indicators.csv。"))

# ---------- 表3 AI 營收籃子
rows = [[l.split("（")[0], esc(r["指標"]), r["季末"], f"{r['值']} 十億美元", f"{r['分母值']} 十億美元", fmt(v, 1) + "%", "是" if r["同源"] == "是" else "否", tag(r["標記"])] for l, v, r in share]
cards.append(card("t3", "表 3｜AI 營收籃子", "圖 3 的數字：各公司揭露的 AI 營收與占比",
    f"{len(share)} 家公司中，占比超過 5% 的有 {sum(1 for _, v, _ in share if v > 5)} 家。",
    table(["公司", "揭露的指標", "季末", "AI 營收", "分母（年化或當季營收）", "占比", "與模型供應方同源", "來源性質"], rows, num_from=3),
    "同源＝該公司同時是模型或算力的供應方，其 AI 營收與上游重複，不計入中位數。",
    "ai_rev_basket.csv。"))

# ---------- 表4 替代風險評分
RISK = rd("subst_risk.csv")
for r in RISK:
    reg(P, "表4", f"{r['公司']} 替代風險分數", float(r["分數"]), "subst_risk.csv 分數")
RISK.sort(key=lambda r: -float(r["分數"]))
rows = [[esc(r["公司"]), r["代號"], r["分數"], r["等級"], esc(r["地位表AI方向"]), esc(r["R1依據"][:40]), esc(r["R2依據"][:40])] for r in RISK]
hi = [r["公司"] for r in RISK if r["等級"] in ("高", "中高")]
cnt = {}
for r in RISK:
    cnt[r["等級"]] = cnt.get(r["等級"], 0) + 1
cards.append(card("t4", "表 4｜誰可能被替代", "已建模的軟體公司，被 AI 替代的風險各是多少？",
    f"{len(RISK)} 家已評分的公司中：" + "、".join(f"{k} {v} 家" for k, v in cnt.items()) + "。分數＝兩個風險題（產品是否會被模型直接取代、是否按人頭計價，各 0 或 1）相加，再減去一個保護題（是否為記錄系統或握有專有資料，是則減 1），所以最高 2 分。按用量計價的基礎設施軟體分數最低。",
    table(["公司", "代號", "分數（最高 2）", "等級", "AI 對其方向", "產品被模型取代的依據（節錄）", "計價方式的依據（節錄）"], rows, num_from=2),
    "分數是研究判斷，依據為各公司研究檔中引用的原文；「未找到」代表目前沒有證據，不代表沒有風險。",
    "subst_risk.csv。"))

# ---------- 表5 IT 服務人均營收
ITS = rd("subst_it.csv")
rows = []
prev = {}
for r in ITS:
    emp = float(r["員工數"]) * (1000 if r["員工單位"] == "千人" else 1)
    rev = float(r["營收"])
    unit = r["營收單位"]
    per = rev / emp * {"千美元": 1, "百萬美元": 1000, "百萬日圓": 1000}[unit]
    cur = "千美元" if "美元" in unit else "千日圓"
    reg(P, "表5", f"{r['公司']} {r['期間']} 人均營收（{cur}）", per, "subst_it.csv 營收 ÷ 員工數")
    reg(P, "表5", f"{r['公司']} {r['期間']} 員工數", emp, "subst_it.csv 員工數")
    ch = "—"
    if r["可比前期"] == "是" and r["公司"] in prev:
        ch = f"{(per / prev[r['公司']][0] - 1) * 100:+.1f}%／{(emp / prev[r['公司']][1] - 1) * 100:+.1f}%"
    prev[r["公司"]] = (per, emp)
    rows.append([r["公司"], r["期間"], fmt(emp / 1000, 1), fmt(per, 1) + " " + cur, ch])
acn = [r for r in rows if r[0] == "Accenture"]
_shr = [f"{r[0]} {r[1]}（{r[4]}）" for r in rows if r[4] != "—" and r[4].split("／")[1].startswith("-")]
cards.append(card("t5", "表 5｜IT 服務業：人變少了嗎", "外包與顧問公司的員工數與人均營收怎麼變？",
    f"如果 AI 開始替代外包人力，會先看到「營收成長、人數不成長」。Accenture 最新一年人均營收 {acn[-1][3]}，年增與人數年增為 {acn[-1][4]}：<b>人數仍在增加，還看不到明確的人力替代</b>。但表中已出現過員工數減少的年度：{'、'.join(_shr) or '目前沒有'}（括號內為人均營收年增／員工數年增），之後是否再出現要留意。這是替代論點的領先指標，每年財報更新。",
    table(["公司", "財年", "員工數（千人）", "人均營收", "人均營收年增／員工數年增"], rows, num_from=2),
    "人均營收＝年營收 ÷ 期末員工數。只有標示為可比的相鄰年度才計算年增。",
    "subst_it.csv。"))

lead = [f"<b>用的人很多</b>：美國成人使用率 {fmt(us_now, 0)}%，日韓台都在四到五成；但企業使用率只有 {fmt(ent_us, 0)}–{fmt(ent_eu, 0)}%，工作中的 AI 工時占比一年來持平在 {fmt(hrs[-1], 0)}% 上下。",
        f"<b>付的錢還少</b>：應用層公司 AI 營收占比中位數 {fmt(med, 1)}%。token 用量兩年 {fmt(gv[-1] / gv[0], 0)} 倍，遠快於營收，由此推論（本層沒有單價資料，不是直接量到的）每個 token 的價格在大跌，價值多數留在上游或使用者手上。",
        "<b>最該追蹤</b>：(1) AI 營收占比有沒有從個位數往上走；(2) 按人頭計價的軟體公司淨留存率是否跌破 100%；(3) IT 服務業是否出現營收成長而人數下降。"]
tiles = [("美國成人使用率", f"{fmt(us_now, 0)}%", "", f"{IND['C1_PEW']['前值期間']} 年 {fmt(us_prev, 0)}%"), ("AI 輔助工時占比", f"{fmt(hrs[-1], 1)}%", "", "美國全體就業者"), ("AI 營收占比中位數", f"{fmt(med, 1)}%", "", "應用層公司"), ("Google 月 token", f"{fmt(gv[-1], 0)}", "兆", f"兩年 {fmt(gv[-1] / gv[0], 0)} 倍")]
navs = [("c1", "圖1 觸及"), ("c2", "圖2 工時"), ("c3", "圖3 AI營收"), ("c4", "圖4 用量"), ("c5", "圖5 留存率"), ("t1", "表1 主指標"), ("t2", "表2 速度"), ("t3", "表3 籃子"), ("t4", "表4 替代風險"), ("t5", "表5 IT服務")]
foot = "資料：software_ai/adoptonomics/data/ 的輸入 CSV（indicators、timeseries、ai_rev_basket、velocity、subst_nrr、subst_risk、subst_it、bridge_inputs）。本頁所有數字由程式自 CSV 讀出或依登錄算式計算，未手寫。"
out = page("Adoptonomics｜AI 在軟體端：用了多少、付了多少、誰被替代", "需求層（軟體與網路服務）。讀法：先看 5 張圖，再看 5 張表；每張下方可展開看算法與來源。", lead, tiles, cards, foot, navs, meta_line(P, [("Adoptonomics", os.path.basename(sorted(glob.glob(os.path.join(ROOT, "software_ai/adoptonomics/dist/*_Adoptonomics_v*.xlsx")))[-1]))]))
open(sys.argv[1], "w").write(out)
write_ledger(sys.argv[2])
print("ok", len(LEDGER))
