#!/usr/bin/env python3
"""Adoptonomics（AI 滲透與閉環帳）建置程式。

用法（repo 根目錄）：python3 software_ai/adoptonomics/build_adoptonomics.py
產出：software_ai/adoptonomics/dist/<日期>_Adoptonomics_<版本>.xlsx（唯一事實基礎；全部計算以 Excel 公式寫入）。
輸入：data/indicators.csv、data/bridge_inputs.csv、data/timeseries.csv（可用 Excel 開啟編輯）、data/tk_snapshot.json（Tokenomics 唯讀快照）。
建完後以 LibreOffice 重算並存回快取值，再跑 check_adoptonomics.py。
"""
import csv, json, os, shutil, subprocess, sys, tempfile
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.workbook.defined_name import DefinedName

HERE = Path(__file__).resolve().parent
VERSION = "v0.5"
DATE = "20261226"
OUT = HERE / "dist" / f"{DATE}_Adoptonomics_{VERSION}.xlsx"

F = "Arial"
f_title = Font(name=F, size=14, bold=True)
f_h = Font(name=F, size=10, bold=True, color="FFFFFF")
f_sec = Font(name=F, size=11, bold=True, color="1F3864")
f_txt = Font(name=F, size=10)
f_in = Font(name=F, size=10, color="0000FF")      # 輸入（藍）
f_link = Font(name=F, size=10, color="008000")    # 跨頁連結（綠）
f_calc = Font(name=F, size=10, color="000000")    # 公式（黑）
f_note = Font(name=F, size=9, italic=True, color="595959")
fill_h = PatternFill("solid", fgColor="1F3864")
fill_sec = PatternFill("solid", fgColor="DDEBF7")
fill_key = PatternFill("solid", fgColor="FFF2CC")
wrap = Alignment(wrap_text=True, vertical="top")
thin = Side(style="thin", color="BFBFBF")
box = Border(top=thin, bottom=thin, left=thin, right=thin)

wb = Workbook()
wb.remove(wb.active)
LAYOUT = []          # (sheet, kind, r1, r2, ncols, title)


def read_csv(name):
    with open(HERE / "data" / name, encoding="utf-8") as fh:
        return list(csv.DictReader(fh))


def num(s):
    try:
        return float(s)
    except (TypeError, ValueError):
        return s


class Sheet:
    def __init__(self, name, widths):
        self.ws = wb.create_sheet(name)
        self.name = name
        self.r = 1
        for i, w in enumerate(widths, 1):
            self.ws.column_dimensions[CL(i)].width = w
        self.ws.sheet_view.showGridLines = False

    def title(self, text, sub=None):
        self.ws.cell(self.r, 1, text).font = f_title
        LAYOUT.append((self.name, "title", self.r, self.r, 1, text))
        self.r += 1
        if sub:
            self.note(sub)
        self.r += 1

    def note(self, text):
        c = self.ws.cell(self.r, 1, text)
        c.font = f_note
        c.alignment = Alignment(wrap_text=False, vertical="top")
        LAYOUT.append((self.name, "note", self.r, self.r, 1, text))
        self.r += 1

    def table(self, title, header, rows, fonts=None, fmts=None, key_rows=()):
        """rows：值或以 = 開頭的公式；fonts：每欄字體（預設文字）；fmts：每欄數字格式。回傳 (第一列, 最後一列)。"""
        ws = self.ws
        c = ws.cell(self.r, 1, title)
        c.font = f_sec
        for j in range(1, len(header) + 1):
            ws.cell(self.r, j).fill = fill_sec
        self.r += 1
        for j, h in enumerate(header, 1):
            c = ws.cell(self.r, j, h)
            c.font, c.fill, c.alignment, c.border = f_h, fill_h, wrap, box
        hr = self.r
        self.r += 1
        r1 = self.r
        for i, row in enumerate(rows):
            for j, v in enumerate(row, 1):
                c = ws.cell(self.r, j, v)
                is_f = isinstance(v, str) and v.startswith("=")
                fnt = (fonts[j - 1] if fonts and fonts[j - 1] else None)
                if fnt is None:
                    fnt = (f_link if is_f and ("!" in v or "BR_" in v) else f_calc if is_f else f_in if isinstance(v, (int, float)) else f_txt)
                elif is_f and fnt is f_in:
                    fnt = f_link if "!" in v or "BR_" in v or "TK_" in v else f_calc
                c.font, c.alignment, c.border = fnt, wrap, box
                if fmts and fmts[j - 1] and (isinstance(v, (int, float)) or is_f):
                    c.number_format = fmts[j - 1]
                if i in key_rows:
                    c.fill = fill_key
            self.r += 1
        r2 = self.r - 1
        LAYOUT.append((self.name, "table", hr, r2, len(header), title))
        self.r += 1
        return r1, r2


def define(name, ref):
    wb.defined_names[name] = DefinedName(name, attr_text=ref)


def val(iid, col="G"):
    return f'INDEX(In!${col}:${col},MATCH("{iid}",In!$A:$A,0))'


ind = read_csv("indicators.csv")
bri = read_csv("bridge_inputs.csv")
ts = read_csv("timeseries.csv")
vel = read_csv("velocity.csv")
bas = sorted(read_csv("ai_rev_basket.csv"), key=lambda b: (b["id"], b["季末"]))
WT_DIR = HERE.parent.parent / "wattonomics" / "data"
wt = json.load(open(WT_DIR / (WT_DIR / "CURRENT_SNAPSHOT").read_text().strip(), encoding="utf-8"))
WTV = f'{wt["source"]["file"]}（{wt["source"]["version"]}）'
tk = json.load(open(HERE / "data" / "tk_snapshot.json", encoding="utf-8"))
TKI = tk["items"]
TKV = f'{tk["source"]["file"]}（{tk["source"]["version"]}，commit {tk["source"]["commit"][:7]}，擷取 {tk["source"]["extractedAt"]}）'

def tsv(iid, per):
    return next(float(t["值"]) for t in ts if t["id"] == iid and t["期間"] == per)


# ---------------------------------------------------------------- README
s = Sheet("README", [26, 110])
s.title("Adoptonomics｜AI 滲透與閉環帳", f"版本 {VERSION}｜建置 {DATE[:4]}-{DATE[4:6]}-{DATE[6:]}｜事實來源是 data/ 下的 CSV；本活頁簿是由 CSV 產生的計算成品，不要在這裡改值。")
s.table("這份檔案回答什麼", ["項目", "內容"], [
    ["命題", "AI 的能力與算力供給成長很快；使用者（企業與個人）用了多少、用得多深、花了多少錢、拿回多少回報。前三項是「滲透」，第四項是「閉環」。"],
    ["為什麼不是單一數字", "滲透率是比率，分子分母都要定義；AI 有大量免費使用、嵌在既有產品裡、同一人用多家三個性質，單一比率不成立。這是題目本身的性質（分不出來），不是資料沒找到。"],
    ["四層", "觸及（多少單位在用）、強度（用得多深）、金額（花了多少錢）、回報（拿回多少）；企業端與消費端分開，按「誰付錢」切。"],
    ["讀法規則", "只在主指標與對照方向一致時下結論；方向相反時只報告分歧，不取平均。來源有利害關係的數字只當對照或上限，不當基準。"],
    ["與上下游的關係", "上游（token 量、價格、模型公司數字）權威在 AI供應鏈，本檔只讀 Tokenomics 快照；下游是 AI 軟體地圖與個股模型（營收單位五原型）。滲透率不進帳：上游用量對帳、下游用金額對帳，滲透率負責解釋金額為什麼動。"],
    ["token 的品質校準", "不同層級模型的 token 品質與價格不同，不可直接相加或相比。凡用到 token 量，先換算成 Sol 當量（見 TokCal 頁）；未校準的數字一律標示「未校準」。"],
    ["Tokenomics 快照", TKV],
    ["Wattonomics 快照", WTV + "；只讀全市場年底與年平均上線 GW、當年新增毛額與證據比例，用於 Velocity、Basket 頁"],
])
s.table("工作表", ["工作表", "內容"], [
    ["Ladder", "階梯總表：兩端 × 四層的主指標、對照與判讀（公式讀 In）"],
    ["Defs", "定義：每一層的分子、分母與狀態"],
    ["In", "指標登錄與最新讀數（輸入；衍生值以公式讀 Bridge）"],
    ["Bridge", "對帳橋的原始輸入與席位橋、金額橋"],
    ["Vendors", "模型商營收對帳（v0.5）：兩家模型商的實際營收對 Menlo 的企業 AI 支出估計"],
    ["Closure", "閉環檢驗：能力與採用的落差、回報倍數與成立條件、可驗證領域對照"],
    ["Velocity", "速度：需求端各指標的年化倍數與加速度，對供給端上線 GW 的擴張倍數（錯配比）"],
    ["Basket", "季頻 AI 營收籃子（v0.2）：逐家逐季的 AI 營收揭露、相鄰兩次的速度對同期供給、AI 營收滲透階段、重判條件第 7 項"],
    ["Subst", "替代面的間接量（v0.2）：IT 服務公司人數與每人營收、軟體公司淨留存率"],
    ["TokCal", "token 層級校準（Sol 當量）與 token 橋試算（只量測，不進帳）"],
    ["Axis", "分類軸：營收單位五原型與對應的滲透指標；22 個職業的節省與輔助工時（v0.2）"],
    ["TS", "時間序列"],
    ["Gaps", "缺口、沒查的題目、重判條件"],
    ["Decisions", "決策紀錄"],
    ["Checks", "核對"],
])
s.table("標記與顏色", ["標記", "意思"], [
    ["Verified", "官方統計或可公開查核"],
    ["Interested-party", "來源有利害關係；只當對照或上限"],
    ["Derived", "由其他數字換算；強度不高於換算所用的輸入"],
    ["Analogy／Assumed", "由可比對象估計／無實證依據；只給區間，不當點值，不得作主指標"],
    ["藍字／黑字／綠字", "輸入／同頁公式／跨頁或快照連結"],
])

# ---------------------------------------------------------------- Bridge（先建，In 會引用其名稱）
s = Sheet("Bridge", [22, 44, 14, 16, 26, 16, 46, 60])
s.title("Bridge｜對帳橋", "上半是原始輸入（藍字）；下半是席位橋與金額橋（公式）。In 頁的衍生指標由這裡的名稱計算。")
rows = [[b["name"], b["說明"], num(b["值"]), b["單位"], b["期間"], b["標記"], b["備註"], b["網址"]] for b in bri]
r1, r2 = s.table("原始輸入", ["名稱", "說明", "值", "單位", "期間", "標記", "備註", "網址"], rows, fmts=[None, None, "#,##0.###", None, None, None, None, None])
BR_ROWS = (r1, r2)
for i, b in enumerate(bri):
    define(b["name"], f"Bridge!$C${r1 + i}")
s.table("席位橋（逐家做；此處以 Copilot 示範）", ["項目", "算式", "值", "單位", "標記", "讀法"], [
    ["席位附加率", "付費席位 ÷ 商用席位", "=BR_CopilotSeats/BR_M365Seats", "%", "Derived", "分母為 2026-01 揭露值，期間與分子不同"],
    ["營收上限", "席位 × 牌價 × 12", "=BR_CopilotSeats*BR_CopilotPx*12/1000", "十億美元", "Derived", "上限：實收因折扣與組合方案較低；牌價未查證"],
    ["席位季增", "本季 ÷ 前一季 − 1", "=BR_CopilotSeats/BR_CopilotSeatsPrev-1", "%", "Derived", ""],
], fmts=[None, None, "0.0%;-0.0%", None, None, None])
ws = s.ws
ws.cell(s.r - 3, 3).number_format = "0.0"
s.table("金額橋（需求側支出 對 供給側營收）", ["項目", "算式", "值", "單位", "標記", "讀法"], [
    ["需求側：企業 AI 支出", "Menlo 年化", "=BR_Menlo", "十億美元", "Interested-party", "原文為問卷加由下而上模型（輸入含公開財報與第三方報告）；若輸入含供應商營收，與供給側「相符」就不是獨立驗證"],
    ["其中應用層占比", "應用層 ÷ 全部", "=BR_MenloApp/BR_Menlo", "%", "Derived", ""],
    ["年增倍數", "本年 ÷ 前一年", "=BR_Menlo/BR_MenloPrev", "倍", "Derived", "前一年為回溯值"],
    ["獨立路徑數", "", 1, "條", "", "要成為驗證，需求側須改用獨立來源（例如每員工支出 × 企業數與員工數）；目前沒有"],
], fmts=[None, None, "#,##0.0", None, None, None])
ws.cell(s.r - 4, 3).number_format = "0.0%"
ws.cell(s.r - 2, 3).number_format = "0"

# ---------------------------------------------------------------- In
s = Sheet("In", [16, 8, 7, 44, 22, 34, 11, 9, 10, 20, 11, 20, 10, 8, 16, 14, 40, 12, 12, 46, 60])
s.title("In｜指標登錄與最新讀數", "一列一個資料源。值為藍字者是輸入；黑／綠字是公式（由 Bridge 的原始輸入換算）。區間型讀數在「區間上緣」欄填上緣。")
hdr = ["ID", "層", "端", "定義（分子 ÷ 分母）", "角色", "資料源", "最新值", "區間上緣", "單位", "期間", "前值", "前值期間", "變動", "方向", "標記", "乾淨程度", "查證狀態（2026-12-01）", "頻率", "起始", "口徑風險", "網址"]
rows = []
base = s.r + 2
for i, d in enumerate(ind):
    r = base + i
    v = d["值"] if d["值"].startswith("=") else num(d["值"])
    p = d["前值"] if d["前值"].startswith("=") else (num(d["前值"]) if d["前值"] != "" else None)
    hi = num(d["區間上緣"]) if d["區間上緣"] != "" else None
    rows.append([d["id"], d["層"], d["端"], d["定義"], d["角色"], d["資料源"], v, hi, d["單位"], d["期間"], p, d["前值期間"],
                 f'=IF(K{r}="","—",G{r}-K{r})', f'=IF(K{r}="","—",IF(G{r}>K{r},"升",IF(G{r}<K{r},"降","平")))',
                 d["標記"], d["乾淨程度"], d["查證"], d["頻率"], d["起始"], d["口徑風險"], d["網址"]])
fm = [None] * 21
fm[6] = fm[7] = fm[10] = "#,##0.00"
fm[12] = "+#,##0.00;-#,##0.00;0.00"
r1, r2 = s.table("指標", hdr, rows, fmts=fm)
assert r1 == base
IN_ROWS = (r1, r2)
s.ws.freeze_panes = s.ws.cell(r1, 2)

# ---------------------------------------------------------------- Defs
s = Sheet("Defs", [8, 8, 30, 40, 40, 34, 46])
s.title("Defs｜定義", "企業端與消費端按「誰付錢」切；AI 的範圍只算生成式 AI 與代理人，平台廣告的 AI 產品另列。")
s.table("四層 × 兩端", ["層", "端", "名稱", "分子", "分母", "狀態", "說明"], [
    ["觸及", "企業", "企業使用率", "期間內使用 AI 的企業數", "全體企業", "追蹤（主指標 BTOS）", "最乾淨但最不敏感：用過一次就算"],
    ["觸及", "消費", "個人使用率", "期間內使用生成式 AI 的人", "成人或工作年齡人口", "追蹤（主指標 Pew 年度、聯準季度）", "活躍用戶數（公司自報）只當上限"],
    ["強度", "企業", "工時滲透率", "有生成式 AI 輔助的工時", "就業者總工時", "追蹤（主指標 聯準工時）", "「輔助」不等於「完成」"],
    ["強度", "消費", "付費轉換率", "付費訂閱數", "活躍用戶數", "追蹤（公司自報，量級）", "使用時間份額因需付費面板，暫不追蹤"],
    ["金額", "企業", "AI 營收滲透率（供給側籃子）", "軟體公司 AI 產品年化營收或合約值", "該公司年化營收", "追蹤（逐家取財報，見 Basket 頁）", "定義由揭露方決定，須維護口徑變動紀錄"],
    ["金額", "消費", "平台 AI 廣告產品占比", "AI 全自動廣告產品營收", "平台廣告營收", "追蹤（Meta）", "AI 搜尋占查詢比因分母不揭露，暫不追蹤"],
    ["回報", "企業", "節省工時占比", "受訪者自陳因 AI 節省的工時", "就業者總工時", "追蹤（主指標 聯準節省工時）", "2026-12-01 新增此層，用來檢驗閉環；2026-12-02 確認保留"],
    ["回報", "消費", "（無可追蹤指標）", "", "", "缺口", "消費者剩餘沒有公開的定期量測；以付費轉換與續訂間接觀察"],
    ["替代", "企業", "席位流失", "既有軟體減少的席位數", "期初席位數", "觀察清單", "多數公司不揭露席位數（分不出來）；先補淨留存率與外包公司人數"],
])
s.table("乾淨程度判準（先寫定）", ["等級", "判準"], [
    ["高", "官方或學術機構、抽樣有代表性、問法穩定四期以上"],
    ["中", "真實交易或公司財報揭露，但樣本有偏或定義由揭露方決定"],
    ["低", "口徑近期變動、單一利害方自報且無法查核、或樣本自選"],
])

# ---------------------------------------------------------------- Ladder
s = Sheet("Ladder", [8, 8, 30, 12, 8, 30, 12, 8, 30, 12, 8, 34])
s.title("Ladder｜階梯總表", "值與方向由 In 頁讀入。判讀規則：主指標與對照一方向一致才下結論；方向不同只報告分歧；主指標或對照缺可比前值時不下結論。")
LAD = [
    ("企業", "觸及", "E1_BTOS", "E1_EU", "E2_RAMP"),
    ("企業", "強度", "E3_RPS_HRS", "E8_OR_AGENT", "E3_RPS_HRS_CM"),
    ("企業", "金額", "E5_CRM", "E5_WDAY", "E4_COPILOT"),
    ("企業", "回報", "R1_RPS_TS", "R2_MCK_EBIT", "R1_RPS_TS_CM"),
    ("消費", "觸及", "C1_RPS_NW", "C1_PEW", "C2_CHATGPT"),
    ("消費", "強度", "C4_PAID", "C4_TW", None),
    ("消費", "金額", "C10_META", None, None),
]
rows = []
base = s.r + 2
for i, (end, layer, m, a, b) in enumerate(LAD):
    r = base + i

    def trio(iid):
        if not iid:
            return ["—", None, "—"]
        return [f'={val(iid, "F")}&"（"&{val(iid, "J")}&"）"', f"={val(iid)}", f'={val(iid, "N")}']
    judge = (f'=IF(E{r}="—","主指標缺可比前值，不下結論（對照方向："&H{r}&"、"&K{r}&"，僅供參考）",'
             f'IF(H{r}="—","對照缺可比前值，不下結論",IF(E{r}=H{r},"一致："&E{r},"分歧：主指標"&E{r}&"、對照"&H{r}&"；只報告，不下結論")))')
    rows.append([end, layer] + trio(m) + trio(a) + trio(b) + [judge])
f9 = [None, None, None, "#,##0.00", None, None, "#,##0.00", None, None, "#,##0.00", None, None]
r1, r2 = s.table("兩端 × 四層", ["端", "層", "主指標（期間）", "值", "方向", "對照一（期間）", "值", "方向", "對照二或同源分項（期間）", "值", "方向", "判讀"], rows, fmts=f9)
LAD_ROWS = (r1, r2)
s.note("單位見 In 頁；百分比型指標的值以「%」為單位（例如 4.71 表示 4.71%）。")
s.note("方向是各指標自己最近一次可比變動（比較期間見 In 頁「前值期間」），同一列的指標比較期間不一定相同。第三組若與主指標出自同一調查（例如職業別分項），不是獨立路徑。")
s.r += 1
s.table("現況判讀（2026-12-26 寫定；讀數更新時須重寫）", ["問題", "能說的", "不能說的"], [
    ["誰在用、用得多深", "企業端的家數仍在快速增加：歐盟 2026 年 32.5%（前一年 20.0%）、美國 BTOS 24.7%（前一年同一波 17.2%）、Ramp 付費率 57.8%（前一年 44.3%）。員工端兩個調查方向相反：聯準調查的工作使用率由 2026Q2 的 45.2% 連兩季降到 38.2%，Gallup 到 2026-08 仍上升到 53%。深度分化：全體 AI 輔助工時占比連兩季下降到 4.71%，電腦與數學職業 2026Q4 為 15.07%。",
     "工作使用率是否真的下降：兩個調查的問法與門檻不同，聯準調查 2026Q4 的下降還沒有第二個來源證實，發布單位也沒有說明原因。電腦與數學職業單季波動很大（2026Q2 15.14、Q3 11.57、Q4 15.07）。"],
    ["錢流到哪裡", "主要流到模型商與 AI 原生業者：Anthropic 與 OpenAI 2026Q3 合計單季營收見 Vendors 頁；Menlo 估應用層支出 77% 由 AI 原生業者拿走（前一年 63%）。既有軟體與服務公司有揭露者，AI 營收占比中位數仍是個位數（Basket 頁）。支出集中：Ramp 中位數企業每名員工每月 16.10 美元，前 1% 為 9,656.30 美元。",
     "Menlo 的總額是否可靠：它是 Anthropic 的股東，三家模型商 1,227 億美元的估計高於由兩家公司營收推算的企業端（Vendors 頁；三家對兩家、占比是約數，不能據此判斷 Menlo 高估），差額含 Google、透過 Microsoft Azure 賣出的 OpenAI 模型與時點差，拆不開。籃子只含自願揭露的公司，不能代表整個應用層。"],
    ["花的錢拿得回來嗎", "節省工時以平均薪資評價後，要蓋過全部企業 AI 部署支出，實現率門檻見 Closure 頁；支出一年約五倍、自陳節省工時沒有跟著增加，門檻比前一年大幅升高；2026Q3 與 Q4 的節省工時差一季就讓門檻差約 20 個百分點，只能當區間讀。McKinsey 2026 調查（利害方、自陳）：八成稱個人生產力提升，三成七稱 AI 對公司 EBIT 有貢獻，後者與一年前大致相同。",
     "回報倍數的基準值。實現率與間接投入都沒有實證依據；只算工時、不算營收增加與品質；Menlo 的範圍若含美國以外，美國薪資會低估回報。"],
    ["速度跟得上供給嗎", "見 Velocity 頁 C 段：企業端金額多數長得比同期供給快，企業端的家數、人數與工時都比供給慢，消費端也是。",
     "覆蓋率夠不夠：起點覆蓋率與 token 單價路徑權威在上游。來源多為公司自報、多為下限值、口徑逐季改名。GW 由 Wattonomics 快照讀入，換版後數字會變。"],
])

# ---------------------------------------------------------------- Vendors（v0.5：模型商營收對帳）
VREF = read_csv("vendor_refs.csv")


def vsrc(d, _c={}):
    """模型公司的數字一律讀該公司個股模型的來源表（唯一來源），本檔不抄值。"""
    if d["檔案"] not in _c:
        _c[d["檔案"]] = {r["id"]: r for r in csv.DictReader(open(HERE.parent.parent / d["檔案"], encoding="utf-8-sig"))}
    return _c[d["檔案"]][d["來源id"]]


s = Sheet("Vendors", [26, 44, 14, 16, 20, 16, 60])
s.title("Vendors｜模型商營收對帳", "問題：企業 AI 支出的第三方估計，能不能和模型商實際收到的錢對上。營收唯讀自兩家公司的個股模型來源表。Anthropic 對雲端通路採總額認列、OpenAI 採淨額，兩家相加只看量級。")
rows = [[d["name"], d["說明"], float(vsrc(d)["value"]), d["單位"], d["期間"], vsrc(d).get("tag") or vsrc(d).get("標記") or "", f'{d["檔案"]} {d["來源id"]}'] for d in VREF]
r1, r2 = s.table("A. 模型商營收（連結）", ["名稱", "說明", "值", "單位", "期間", "標記", "來源"], rows, fonts=[None, None, f_link, None, None, None, None], fmts=[None, None, "#,##0.000", None, None, None, None])
for i, d in enumerate(VREF):
    define(d["name"], f"Vendors!$C${r1 + i}")
r1, _ = s.table("B. 對帳", ["項目", "算式", "值", "單位", "", "標記", "讀法"], [
    ["兩家合計單季營收", "2026Q3", "=VR_ANT_26Q3+VR_OAI_26Q3", "十億美元／季", None, "Derived", "兩家認列口徑不同"],
    ["兩家企業端年化營收", "Σ 季營收 × 4 × 企業占比", "=(VR_ANT_26Q3*VR_ANT_ENT+VR_OAI_26Q3*VR_OAI_ENT)*4", "十億美元／年", None, "Derived", "Anthropic 企業占比是 2025-10 的舊值；2026 前九月非訂閱營收占比見下列，量級相近"],
    ["Anthropic 非訂閱營收占比", "1 − 訂閱 ÷ 前三季營收", "=1-VR_ANT_SUB9M/(VR_ANT_26Q1+VR_ANT_26Q2+VR_ANT_26Q3)", "比例", None, "Derived", "非訂閱＝按用量計費；訂閱也含企業席位，所以不等於企業占比"],
    ["兩家企業端年化營收（用最新年化值）", "Σ 年化營收 × 企業占比", "=VR_ANT_RR*VR_ANT_ENT+VR_OAI_RR*VR_OAI_ENT", "十億美元／年", None, "Derived", "10 月底與 11 月底的時點值，偏高的讀法"],
    ["Menlo 估三家模型商的企業收入", "含 Google", "=BR_MenloLabs", "十億美元／年", None, "Interested-party", ""],
    ["Menlo ÷ 兩家企業端（季營收年化）", "", "=BR_MenloLabs/C{1}", "倍", None, "Derived", "差額含 Google、Azure 通路賣出的 OpenAI 模型（記在 Microsoft）、時點差與高估，拆不開"],
    ["Menlo ÷ 兩家企業端（最新年化值）", "", "=BR_MenloLabs/C{3}", "倍", None, "Derived", ""],
    ["OpenAI 2025 下半年平均單季營收", "（全年 − 上半年）÷ 2", "=(VR_OAI_FY25-BR_OaiH1_2025)/2", "十億美元／季", None, "Derived", "上半年為媒體報導約值；沒有第三、第四季分季"],
    ["Anthropic 2026Q3 ÷ 2025Q3", "", "=VR_ANT_26Q3/VR_ANT_25Q3", "倍", None, "Derived", ""],
    ["OpenAI 2026Q3 ÷ 2025 下半年平均單季", "", "=VR_OAI_26Q3/C{7}", "倍", None, "Derived", "分母含第四季，低估一年倍數"],
], fmts=[None, None, "#,##0.00", None, None, None, None], key_rows=(1, 5))
for k in (5, 6, 9):
    c = s.ws.cell(r1 + k, 3)
    for j in (1, 3, 7):
        c.value = c.value.replace("{%d}" % j, str(r1 + j))
VD = r1
s.r += 1

# ---------------------------------------------------------------- Closure
s = Sheet("Closure", [44, 16, 16, 16, 16, 60])
s.title("Closure｜閉環檢驗", "問題一：AI 越來越強，使用者跟得上嗎（能力與採用的落差）。問題二：花錢用 AI 拿得回值得的回報嗎（回報倍數與成立條件）。")
r1, _ = s.table("A. 能力與採用的落差（同一年內的成長倍數）", ["項目", "本期", "一年前", "倍數", "標記", "讀法"], [
    ["供給與用量：Google 全產品每月 token（未校準）", "=BR_GoogleTok", "=BR_GoogleTokPrev", "=B{r}/C{r}", "Interested-party→Derived", "未分層級、含免費與嵌入式使用；只看方向與量級"],
    ["人頭：Gemini 應用程式月活躍用戶", "=BR_GeminiMAU", "=BR_GeminiMAUPrev", "=B{r}/C{r}", "Interested-party→Derived", "期間與 token 錯開約四個月"],
    ["深度：美國 AI 輔助工時占比", f"={val('E3_RPS_HRS')}", tsv("E3_RPS_HRS", "2025Q4"), "=B{r}/C{r}", "Verified→Derived", "一年前為 2025Q4；最新值 2026Q4，連兩季下降"],
    ["回報：美國 AI 節省工時占比", f"={val('R1_RPS_TS')}", tsv("R1_RPS_TS", "2025Q4"), "=B{r}/C{r}", "Verified→Derived", "一年前為 2025Q4；最新值 2026Q4，連兩季下降"],
], fmts=[None, "#,##0.00", "#,##0.00", '0.00"x"', None, None])
A1 = r1
for k in range(4):
    for col in (2, 3, 4):
        c = s.ws.cell(r1 + k, col)
        if isinstance(c.value, str):
            c.value = c.value.replace("{r}", str(r1 + k))
r1, _ = s.table("落差倍數", ["項目", "值", "", "", "標記", "讀法"], [
    ["token 成長 ÷ 人頭成長", f"=D{A1}/D{A1 + 1}", None, None, "Derived", "token 成長遠快於人頭成長；來源（代理人、嵌入式、推理 token 增加）分不出來"],
    ["token 成長 ÷ 工時占比成長", f"=D{A1}/D{A1 + 2}", None, None, "Derived", "全球 token 對美國工時，範圍不同，只看量級"],
], fmts=[None, '0.0"x"', None, None, None, None], key_rows=(1,))
GAPR = r1
s.note("判讀：公開 token 量一年數倍，美國人的 AI 輔助工時占比年比下降。至少有以下解釋，目前分不出來：代理人自動執行、嵌入式與免費使用（例如搜尋摘要）、每任務推理 token 增加、全球對美國的範圍差、社會吸收較慢。")
s.r += 1

r1, _ = s.table("B. 回報倍數：先看敏感度（美國；節省工時的價值 ÷ AI 投入）", ["輸入", "值", "單位", "", "標記", "說明"], [
    ["節省工時占比 s", f"={val('R1_RPS_TS')}/100", "占總工時", None, "Verified（自陳）", "受訪者自陳，不是實測產出"],
    ["美國薪資總額 W", "=BR_Wage", "十億美元／年", None, "Verified", "以薪資評價節省的工時"],
    ["節省工時的薪資價值 V = s × W", "=B{a}*B{b}", "十億美元／年", None, "Derived", "以平均薪資評價、只含工時的毛額；不含非工時回報，不是上限"],
    ["直接 AI 支出：只算應用層 S1", "=BR_MenloApp", "十億美元／年", None, "Interested-party", ""],
    ["直接 AI 支出：全部企業 AI 部署 S2", "=BR_Menlo", "十億美元／年", None, "Interested-party", "含模型與基礎設施"],
    ["含間接投入 S3 = S2 × k", "=BR_Menlo*BR_IndirectK", "十億美元／年", None, "Assumed", "k 為整合、驗證、人工複核等間接投入倍數；無實證依據"],
], fmts=[None, "#,##0.0000", None, None, None, None])
B1 = r1
s.ws.cell(B1 + 2, 2).value = f"=B{B1}*B{B1 + 1}"
for k in range(1, 6):
    s.ws.cell(B1 + k, 2).number_format = "#,##0.0"
rhos = [0.25, 0.5, 0.75, 1.0]
rows = [[rho, f"=$A{{r}}*$B${B1 + 2}/$B${B1 + 3}", f"=$A{{r}}*$B${B1 + 2}/$B${B1 + 4}", f"=$A{{r}}*$B${B1 + 2}/$B${B1 + 5}", "Assumed（實現率）", "實現率＝節省的工時真正轉成產出或成本下降的比例；沒有公開量測，只給區間"] for rho in rhos]
r1, r2 = s.table("回報倍數（列：實現率 ρ；欄：投入口徑）", ["實現率 ρ", "÷ S1 應用層", "÷ S2 全部", "÷ S3 含間接", "標記", "說明"], rows,
                 fmts=["0%", '0.00"x"', '0.00"x"', '0.00"x"', None, None])
for k in range(4):
    for col in (2, 3, 4):
        c = s.ws.cell(r1 + k, col)
        c.value = c.value.replace("{r}", str(r1 + k))
        c.font = f_calc
GRID = (r1, r2)
r1, _ = s.table("成立條件：回報 ≥ 投入時，實現率至少要多少", ["投入口徑", "打平實現率 ρ*", "", "", "標記", "讀法"], [
    ["S1 應用層", f"=B{B1 + 3}/B{B1 + 2}", None, None, "Derived", ""],
    ["S2 全部企業 AI 部署", f"=B{B1 + 4}/B{B1 + 2}", None, None, "Derived", "基準讀法"],
    ["S3 含間接投入", f"=B{B1 + 5}/B{B1 + 2}", None, None, "Derived（含 Assumed）", "大於 100% 表示在此假設下單靠節省工時無法打平"],
    ["間接投入倍數 k 的打平門檻（實現率 100%）", f"=B{B1 + 2}/B{B1 + 4}", None, None, "Derived", "k 低於此值時，實現率 100% 仍可打平；k 沒有實證依據"],
], fmts=[None, "0%", None, None, None, None], key_rows=(1,))
BE = r1
s.ws.cell(BE + 3, 2).number_format = '0.00"x"'
s.note("這張表不給基準倍數：實現率與間接投入都沒有實證依據，合理範圍內倍數由遠低於 1 到高於 1，結論會翻。能說的只有成立條件。")
s.note("不含：營收增加、品質提升等非工時回報（會使回報被低估）；免費與個人自費工具（會使投入被低估）。Menlo 的市場規模是美國或全球，原文未寫（分不出來）；若為全球，美國薪資對全球支出會使倍數被低估。")
s.r += 1

occ = [("全體就業者", "R1_RPS_TS", "E3_RPS_HRS"), ("電腦與數學職業（可驗證領域）", "R1_RPS_TS_CM", "E3_RPS_HRS_CM"), ("管理職業", "R1_RPS_TS_MG", None), ("商業與財務職業", "R1_RPS_TS_BF", None)]
rows = [[lab, tsv(a, "2026Q3"), tsv(a, "2026Q4"), "=B{r}/B{a}", "=C{r}/C{a}", tsv(h, "2026Q4") if h else None] for lab, a, h in occ]
r1, _ = s.table("C. 可驗證領域對照（同一調查的職業別分項；值取自 TS 頁）", ["職業群", "節省工時 2026Q3", "節省工時 2026Q4", "對全體倍數 Q3", "對全體倍數 Q4", "輔助工時 2026Q4"], rows,
                fmts=[None, "0.00", "0.00", '0.00"x"', '0.00"x"', "0.00"])
for k in range(4):
    for col in (4, 5):
        c = s.ws.cell(r1 + k, col)
        c.value = c.value.replace("{r}", str(r1 + k)).replace("{a}", str(r1))
CV = r1
s.note("判讀：2026Q4 電腦與數學職業的自陳節省工時高於全體與另兩個職業，前一季則是管理職業最高（5.22 降到 2.30）；職業別樣本小、單季波動大，單季排名不可靠。自陳節省不等於可稽核的損益。")
s.r += 1

s.table("D. 企業層的回報調查（全部有利害關係，只作對照）", ["指標", "值", "單位", "前值", "標記", "讀法"], [
    ["回答「AI 對公司 EBIT 有貢獻」", f"={val('R2_MCK_EBIT')}", "%", f"={val('R2_MCK_EBIT', 'K')}", "Interested-party", "原文：與一年前大致相同（前值由此推得，非原文數字）"],
    ["AI 高績效者（EBIT 至少 5% 來自 AI）", f"={val('R2_MCK_HP')}", "%", f"={val('R2_MCK_HP', 'K')}", "Interested-party", "持平"],
    ["回答「AI 提升了我個人生產力」", f"={val('R2_MCK_IND')}", "%", None, "Interested-party", "與上一列是同一調查的不同問題，不能直接比水準"],
    ["每投入 1 美元回收（早期採用者、有量化者）", f"={val('R3_OMDIA')}", "美元", None, "Interested-party", "樣本偏向成功者，屬高端"],
], fmts=[None, "0.00", None, "0.00", None, None])

# ---------------------------------------------------------------- Velocity
s = Sheet("Velocity", [36, 7, 10, 7, 11, 7, 5, 11, 7, 5, 11, 12, 9, 11, 7, 5, 12, 8, 70])
s.title("Velocity｜速度", f"問題：滲透的速度夠不夠快，跟不跟得上供給端的擴張（收支錯配）。供給端唯讀自 Wattonomics：{WTV}。只量測，不進帳。")
WN = wt["names"]
yrs = [2024, 2025, 2026, 2027, 2028]
rows = []
base = s.r + 2
for i, y in enumerate(yrs):
    r = base + i
    ev = WN.get(f"WIF_Evidence_{y}")
    add = WN.get(f"WIF_MktGW_Add_{y}")
    assert isinstance(add, (int, float)), f"Wattonomics 快照缺 WIF_MktGW_Add_{y}"
    # v0.4：同一涵蓋範圍倍數＝（前一年底＋當年新增毛額）÷ 前一年底；年底值含「新納入存量」（涵蓋範圍擴大）的年份，年底口徑倍數會高估成長。
    rows.append([y, WN.get(f"WIF_MktGW_YE_{y}"), (f"=B{r}/B{r - 1}" if i else None), WN.get(f"WIF_MktGW_Avg_{y}"), (f"=D{r}/D{r - 1}" if i else None), ev,
                 add, (f"=(B{r - 1}+G{r})/B{r - 1}" if i else None), (f"=I{r - 1}*H{r}" if i else 1), (f"=B{r}/(B{r}-G{r})" if i else None),
                 "基準＝公告時程＋已確認延遲" + ("；證據比例低於 0.6，屬邊界外，只作量級" if isinstance(ev, (int, float)) and ev < 0.6 else "")])
r1, r2 = s.table("A. 供給端的擴張速度（全市場上線 IT GW；權威在 AI供應鏈）", ["年", "年底上線 GW", "年底口徑倍數", "年平均上線 GW", "年平均口徑倍數", "證據比例 WIF_Evidence", "當年新增毛額 GW", "同一涵蓋範圍倍數", "鏈結指數（2024 年底＝1）", "敏感度：新納入存量當年不成長的倍數", "說明"], rows,
                 fonts=[f_txt, f_link, None, f_link, None, f_link, f_link, None, None, None, None], fmts=["0", "0.0", '0.00"x"', "0.0", '0.00"x"', "0.00", "0.0", '0.00"x"', "0.000", '0.00"x"', None], key_rows=(2,))
assert r1 == base
VS = base                      # 2024 列；年 y 的年底值在第 VS + (y - 2024) 列
R26 = VS + 2                   # 2026 列
s.note("讀法：下游付費對持有成本的覆蓋率要不惡化，付費金額至少要長得和上線 GW 一樣快。這不是回本條件：還要看起點的覆蓋率（Tokenomics 的回本口徑）；每 GW 持有成本是否固定本檔沒有證據；GW 也含訓練與公司自用，對應的營收不在本頁的需求端數字裡。")
s.note("同期供給倍數的算法（v0.4 起）：先算每年的同一涵蓋範圍倍數＝（前一年底上線 GW＋當年新增毛額）÷ 前一年底上線 GW，逐年連乘成鏈結指數（2024 年底＝1），再以指數在年內做等比內插，取該列自己的起訖年月，換成年化倍數。為什麼不用年底值相除：2025 年底值含當年才納入統計的既有存量（涵蓋範圍擴大，不是當年上線），年底口徑倍數（上表第 3 欄）因此高於同一涵蓋範圍倍數（第 8 欄）；2026 年起沒有新納入存量，兩者相同。年內路徑是假設（Derived）；年平均口徑與年底口徑的差距見上表。同一涵蓋範圍的依據與限制：Wattonomics v0.3.9 的 2025 年新增毛額全部來自 2024 年底已在統計內的玩家（Microsoft、Alphabet、Amazon、Meta、Oracle、CoreWeave、xAI、其他新雲），2025 年才納入的玩家（中國、其他、Nebius、WhiteFiber）當年新增為 0、年底值全數記為新納入存量，所以第 8 欄的分子分母是同一批玩家。這批新納入玩家 2025 年實際成長多少沒有資料；若把它們的年底存量全部當成 2024 年底就已存在、當年沒有成長，全市場倍數的下限見第 10 欄（2025 年約 1.60）。用下限重算時，季頻籃子 2025 年各季的錯配比約 1.16–1.40（大於 1）、消費端付費訂閱約 1.12（大於 1），其餘各格的大於或小於 1 不變；所以 2025 年「金額落後供給」的讀法只在基準口徑下成立。起點早於 2024 年底的列不計：2023 年底的供給基期只有區間（AI供應鏈 2026-12-04：0.63–4.59 IT GW），分不出來。季頻資料一律以季末月計；年度資料以年中計（假設）。")
s.r += 1


def vref(spec):
    """IN＝In 最新值；INP＝In 前值；BR＝Bridge 名稱；TS＝TS 頁（以 SUMIFS 連結）；NUM＝直接數字。"""
    if not spec:
        return None
    kind, _, rest = spec.partition(":")
    if kind == "IN":
        return f"={val(rest)}"
    if kind == "INP":
        return f"={val(rest, 'K')}"
    if kind == "BR":
        return f"={rest}"
    if kind == "TS":
        iid, p2 = rest.split(":")
        tsv(iid, p2)            # 不存在時在建置期就報錯
        return f'=SUMIFS(TS!$D:$D,TS!$A:$A,"{iid}",TS!$C:$C,"{p2}")'
    if kind == "BAS":           # Basket 頁：序列 ID 與季末（YYYY-MM）
        sid, p2 = rest.split(":")
        assert any(b["id"] == sid and b["季末"] == p2 for b in bas), f"Basket 找不到 {sid} {p2}"
        return f'=SUMIFS(Basket!$H:$H,Basket!$A:$A,"{sid}",Basket!$E:$E,"{p2}")'
    return float(rest)


def gw(ycol, mcol, r):
    """鏈結指數等比內插（v0.4 起；同一涵蓋範圍）：IDX(y, m) ＝ IDX(y−1) ×（IDX(y) ÷ IDX(y−1)）^(m ÷ 12)。"""
    ye = lambda off: f"INDEX($I${VS}:$I${VS + len(yrs) - 1},{ycol}{r}-2024+{off})"
    return f"{ye(0)}*({ye(1)}/{ye(0)})^({mcol}{r}/12)"


rows = []
base = s.r + 2
for i, v in enumerate(vel):
    r = base + i
    y1, m1 = map(int, v["本期年月"].split("-"))
    y0, m0 = map(int, v["前期年月"].split("-"))
    p2 = vref(v["再前期"])
    if p2 is not None:
        y2, m2 = map(int, v["再前年月"].split("-"))
        seg2 = [p2, y2, m2, f"=(H{r}/N{r})^(12/((I{r}-O{r})*12+(J{r}-P{r})))", f'=IF(K{r}>Q{r},"加速","減速")']
    else:
        seg2 = [None, None, None, "—", "—"]
    n = f"((F{r}-I{r})*12+(G{r}-J{r}))"
    if v["計量"] == "占比" or (y0, m0) < (2024, 12):
        sup, mism = "不適用", "不適用"
    else:
        start = f"$I${VS}" if (y0, m0) == (2024, 12) else gw('I', 'J', r)
        sup, mism = f"=(({gw('F', 'G', r)})/({start}))^(12/{n})", f"=K{r}/L{r}"
    rows.append([v["指標"], v["端"], v["計量"], v["層"], vref(v["本期"]), y1, m1, vref(v["前期"]), y0, m0,
                 f"=(E{r}/H{r})^(12/{n})", sup, mism] + seg2 + [v["標記"] + "｜" + v["型態"] + "型" + ("｜" + v["備註"] if v["備註"] else "")])
hdr = ["指標", "端", "計量", "層", "本期", "年", "月", "前期", "年", "月", "年化倍數", "同期供給年化倍數", "錯配比", "再前期", "年", "月", "前一段年化倍數", "加速度", "標記｜型態｜備註"]
r1, r2 = s.table("B. 需求端的速度 對 同期供給（年化倍數＝（本期 ÷ 前期）^（12 ÷ 間隔月）；錯配比＝需求年化倍數 ÷ 同期供給年化倍數）", hdr, rows,
                 fonts=[None, None, None, None, None, f_in, f_in, None, f_in, f_in, None, None, None, None, f_in, f_in, None, None, None],
                 fmts=[None, None, None, None, "#,##0.00", "0", "0", "#,##0.00", "0", "0", '0.00"x"', '0.00"x"', "0.00", "#,##0.00", "0", "0", '0.00"x"', None, None])
assert r1 == base
VB = (r1, r2)
s.note("錯配比大於 1 表示該指標在自己的期間內長得比供給端快；小於 1 表示較慢。比率型指標（使用率、占比）在母體大致不變時，倍數近似人數或家數的倍數，但接近上限時自然下降，不能直接解讀為需求減速。")
s.r += 1
rng = lambda col: f"{col}{VB[0]}:{col}{VB[1]}"
nonm = f'(({rng("C")}="人數")+({rng("C")}="企業家數")+({rng("C")}="工時"))'
mon = f'(({rng("C")}="金額")+({rng("C")}="席位")+({rng("C")}="付費訂閱"))'
numq = f'ISNUMBER({rng("M")})'
cells = [("企業", "人數、家數、工時", nonm), ("企業", "金額、席位、付費訂閱", mon), ("消費", "人數、家數、工時", nonm), ("消費", "金額、席位、付費訂閱", mon)]
rows = []
for e_, g_, grp in cells:
    cond = f'({rng("B")}="{e_}")*{grp}*{numq}'
    rows.append([e_, g_, f"=SUMPRODUCT({cond})", f"=MIN(IF({cond}=1,{rng('M')}))", f"=MEDIAN(IF({cond}=1,{rng('M')}))", f"=MAX(IF({cond}=1,{rng('M')}))",
                 f'=SUMPRODUCT({cond}*IF({numq},{rng("M")}>1,0))'])
r1, r2 = s.table("C. 錯配比依「端 × 計量」分格", ["端", "計量", "指標數", "錯配比最低", "中位數", "最高", "大於 1 的個數"], rows,
                 fmts=[None, None, "0", "0.00", "0.00", "0.00", "0"], key_rows=(1,))
VQ = r1
from openpyxl.worksheet.formula import ArrayFormula
for k in range(4):
    for col in (4, 5, 6, 7):          # 第 7 欄 SUMPRODUCT 內含 IF(範圍)，Excel 須為陣列公式（Gemini G-S01 744-01）
        c = s.ws.cell(VQ + k, col)
        c.value = ArrayFormula(c.coordinate, c.value)
s.note("讀法：大於 1 的集中在哪一格。token（端為混合）與不計錯配比的列不在本表。供給端沒有拆企業與消費，每格都是對同一個總供給比。")
s.r += 1
vrow = lambda vid: VB[0] + [v["id"] for v in vel].index(vid)
r1, _ = s.table("D. 彙總", ["項目", "值", "", "", "說明"], [
    ["非金額計量（兩端合計）：有錯配比的指標個數", f"=SUMPRODUCT({nonm}*{numq})", None, None, "起點早於 2024 年底的兩列不計"],
    ["其中錯配比大於 1 的個數", f'=SUMPRODUCT({nonm}*IF({numq},{rng("M")}>1,0))', None, None, "長得比同期供給快"],
    ["非金額計量：年化倍數中位數（全部列）", f"=MEDIAN(IF({nonm}=1,{rng('K')}))", None, None, ""],
    ["非金額計量：錯配比中位數", f"=MEDIAN(IF({nonm}*{numq}=1,{rng('M')}))", None, None, ""],
    ["非金額計量：錯配比最高值", f"=MAX(IF({nonm}*{numq}=1,{rng('M')}))", None, None, "小於 1 表示全部落後同期供給"],
    ["追上同期供給所需的每單位付費倍數（中位數列）", f"=1/B{{med}}", None, None, "1 ÷ 錯配比中位數：人數或工時照現在的速度長，每個單位的付費金額每年要再長這麼多倍，覆蓋率才不惡化"],
    ["同上，最接近供給的一列", f"=1/B{{mx}}", None, None, "1 ÷ 錯配比最高值（所需倍數的低端）"],
    ["每家付費企業支出的年化倍數（量級）", f"=K{vrow('V_MENLO')}/K{vrow('V_RAMP')}", None, None, "企業 AI 支出年化倍數 ÷ 企業付費率年化倍數；兩個來源範圍與期間不同，只是量級"],
    ["敏感度：Meta Advantage+ 改歸企業端時，企業金額格的最低錯配比", f"=MIN(D{VQ + 1},M{vrow('V_METAADV')})", None, None, "付錢的是廣告主；改歸後企業端金額不再一律大於 1，但大於 1 的仍都在企業端"],
    ["未分端的 token 列錯配比", f"=M{vrow('V_TOK')}", None, None, "Google 全產品 token（未校準）；企業與消費混合，不在 C 段四格內"],
    ["有前一段可比的指標：減速個數 ÷ 個數", f'=COUNTIF({rng("R")},"減速")&" ÷ "&(COUNTIF({rng("R")},"加速")+COUNTIF({rng("R")},"減速"))', None, None, "其中 token 由極低基期回落、歐盟為比率型；樣本太少，不據此下結論"],
], fmts=[None, "0.00", None, None, None], key_rows=(3, 5))
VC = r1
for k in (1, 2, 3, 4):
    c = s.ws.cell(VC + k, 2)
    c.value = ArrayFormula(c.coordinate, c.value)
for k in (5, 6):
    c = s.ws.cell(VC + k, 2)
    c.value = c.value.replace("{med}", str(VC + 3)).replace("{mx}", str(VC + 4))
    c.number_format = '0.00"x"'
s.ws.cell(VC + 7, 2).number_format = '0.00"x"'
for k in (8, 9):
    s.ws.cell(VC + k, 2).number_format = '0.00'
for k in (0, 1):
    s.ws.cell(VC + k, 2).number_format = "0"
s.note("判讀（2026-12-26 以新讀數複核，仍成立）：企業端金額格（Menlo、Copilot 席位、三家軟體公司 AI ARR）的錯配比全部大於 1；其中 Copilot 席位是供給端同源（Microsoft），排除後最低值不變；未分端的 Google token 也大於 1。企業端的家數與工時、消費端的人數、消費端的金額與付費訂閱都低於 1。保留：企業端金額全部來自利害方；Salesforce 列的前期是下限值，年化倍數偏向上限；AI ARR 是由低基期起算的新產品，倍數高部分來自基期小；2026 年的同期供給倍數比 2025 年低（同一涵蓋範圍：2.47 對 1.75），同樣的需求速度在 2026 年較容易大於 1；Meta Advantage+ 改歸企業端時，企業金額格的最低值見 D 段。供給端沒有拆兩端，不能說消費端落後是結構性的。缺口多久收斂要另有起點覆蓋率，本頁不回答。v0.4 的變動：同期供給改用同一涵蓋範圍（見 A 段說明）後，期間跨到 2025 年的各列同期供給倍數下降、錯配比上升（非金額計量的錯配比中位數由 0.55 升為 0.65、最高值由 0.72 升為 0.81），各格大於 1 或小於 1 的結論沒有改變。供給倍數取下限（A 段第 10 欄）時，消費端付費訂閱一列會略大於 1，非金額計量仍全部小於 1、企業端金額仍全部大於 1。")
s.note("限制：季頻的金額速度見 Basket 頁；目前每個日曆季只有一到三個序列，重判條件第 7 項的判定門檻（每季至少 3 個序列）多數季達不到。下一步依證據強度對成本排序：首選把籃子擴到更多已揭露 AI ARR 的公司並維持口徑變動紀錄；次佳 Ramp 每員工 AI 支出（月頻、單一利害方）；第三 OpenRouter 每週 token 乘單價（單一平台）。")

# ---------------------------------------------------------------- Basket（v0.2：季頻 AI 營收籃子）
s = Sheet("Basket", [16, 14, 34, 10, 9, 6, 4, 10, 10, 11, 8, 6, 10, 10, 8, 9, 8, 6, 14, 18, 50, 50, 26, 8])
s.title("Basket｜季頻 AI 營收籃子（金額層，企業端）",
        "一列一個公司揭露（季末＝公司會計季度結束月）。速度只在同一序列的相鄰兩次揭露之間計算；同期供給倍數的算法同 Velocity 頁 B 段。來源全部是公司自報（Interested-party）。")


def gwq(ycol, mcol, r):
    ye = lambda off: f"INDEX(Velocity!$I${VS}:$I${VS + len(yrs) - 1},{ycol}{r}-2024+{off})"
    return f"{ye(0)}*({ye(1)}/{ye(0)})^({mcol}{r}/12)"


MONEY = {"ARR", "年化營收", "合約值ACV", "新簽約", "季營收", "累計值"}
rows = []
base = s.r + 2
for i, b in enumerate(bas):
    r = base + i
    y, m = map(int, b["季末"].split("-"))
    prev = bas[i - 1] if i and bas[i - 1]["id"] == b["id"] else None
    den = num(b["分母值"]) if b["分母值"] not in ("", None) else None
    share = f"=H{r}" if b["單位"] == "%" else f"=IF(ISNUMBER(J{r}),H{r}/J{r}*100,\"—\")"
    kind = "金額" if b["計量類型"] in MONEY else ("席位" if b["計量類型"] == "席位" else "不計")
    if b["計量類型"] == "累計值":
        kind = "不計"            # 累計值的相鄰比不是成長率
    if prev and kind != "不計" and prev["單位"] == b["單位"]:
        n = f"((F{r}-F{r - 1})*12+(G{r}-G{r - 1}))"
        gap, mult = f"={n}", f"=(H{r}/H{r - 1})^(12/L{r})"
        py, pm = map(int, prev["季末"].split("-"))
        if (py, pm) >= (2024, 12):
            start = f"Velocity!$I${VS}" if (py, pm) == (2024, 12) else gwq('F', 'G', r - 1)
            sup = f"=(({gwq('F', 'G', r)})/({start}))^(12/L{r})"
            mis = f"=M{r}/N{r}"
        else:
            sup = mis = "不適用"
    else:
        gap = mult = sup = mis = "—"
    rows.append([b["id"], b["company"], b["指標"], b["計量類型"], b["季末"], y, m, num(b["值"]), b["單位"], den, share, gap, mult, sup, mis,
                 f"{y}Q{(m + 2) // 3}", kind, b["同源"], b["標記"], b["查證"], b["口徑備註"], b["網址"], b["分母名稱"], b["納入彙總"]])
hdr = ["序列 ID", "公司", "指標", "計量類型", "季末", "年", "月", "值", "單位", "分母值（同單位）", "占比 %", "間隔月", "年化倍數", "同期供給年化倍數", "錯配比", "日曆季", "速度計量", "供給端同源", "標記", "查證", "口徑備註", "網址", "分母名稱", "納入彙總"]
r1, r2 = s.table("A. 逐家逐季揭露與相鄰兩次的速度", hdr, rows,
                 fonts=[None] * 5 + [f_in, f_in, f_in, None, f_in] + [None] * 14,
                 fmts=[None, None, None, None, None, "0", "0", "#,##0.###", None, "#,##0.###", "0.0", "0", '0.00"x"', '0.00"x"', "0.00"] + [None] * 9)
assert r1 == base
BA = (r1, r2)
s.ws.freeze_panes = s.ws.cell(r1, 3)
s.note("速度只在同一序列、同一單位的相鄰兩次揭露之間計算；前一次早於 2024 年底的不計錯配比（同 Velocity 頁）。累計值（例如累計簽約）的相鄰比不是成長率，不計。原文為「超過 X」的下限值照 X 登錄，見口徑備註。")
s.note("供給端同源＝是：該公司本身是自建算力的雲端大廠，其 AI 營收與供給端是同一批公司的帳，不算需求端的獨立路徑；列出但不進 B 段彙總。")
s.r += 1

br = lambda col: f"Basket!${col}${BA[0]}:${col}${BA[1]}"
lr = lambda col: f"${col}${BA[0]}:${col}${BA[1]}"
qs = sorted({row[15] for row in rows if isinstance(row[14], str) and row[14].startswith("=") and row[17] != "是" and row[16] == "金額" and row[23] == "是"})
grp = lambda q: f'({lr("P")}="{q}")*({lr("Q")}="金額")*({lr("R")}<>"是")*({lr("X")}="是")*ISNUMBER({lr("O")})'
rows = []
base = s.r + 2
for i, q in enumerate(qs):
    rows.append([q, f"=SUMPRODUCT({grp(q)})", f"=IF(B{base + i}=0,\"—\",MEDIAN(IF({grp(q)}=1,{lr('M')})))",
                 f"=IF(B{base + i}=0,\"—\",MEDIAN(IF({grp(q)}=1,{lr('N')})))", f"=IF(B{base + i}=0,\"—\",MEDIAN(IF({grp(q)}=1,{lr('O')})))",
                 f"=IF(B{base + i}=0,\"—\",SUMPRODUCT({grp(q)}*IF(ISNUMBER({lr('O')}),{lr('O')}>1,0)))"])
if not rows:
    rows = [["（無）", 0, "—", "—", "—", "—"]]
r1, r2 = s.table("B. 籃子彙總（依揭露季所在日曆季；只含金額計量、非同源、納入彙總＝是：每家公司每季只取一個序列）", ["日曆季", "序列數", "年化倍數中位數", "同期供給年化倍數中位數", "錯配比中位數", "錯配比大於 1 的個數"], rows,
                 fmts=[None, "0", '0.00"x"', '0.00"x"', "0.00", "0"])
BQ = (r1, r2)
from openpyxl.worksheet.formula import ArrayFormula
for k in range(r2 - r1 + 1):
    for col in (3, 4, 5, 6):
        c = s.ws.cell(r1 + k, col)
        if isinstance(c.value, str) and "IF(" in c.value:
            c.value = ArrayFormula(c.coordinate, c.value)
s.note("日曆季：公司會計季度的結束月對應到所在的日曆季（例如 10 月結束的季度歸 Q4）。各公司揭露時點不同，同一日曆季的列不一定同月。最新一個日曆季若尚未結束，屬期中讀數（多數公司還沒公布）。")
s.r += 1
QL, QP = BQ[1], BQ[1] - 1
if QP >= BQ[0]:
    judge7 = (f'=IF(OR(B{QL}<3,B{QP}<3),"樣本不足（每季至少 3 個序列）",IF(AND(E{QL}<1,E{QP}<1),"觸發","未觸發"))')
    prevq = f"=A{QP}"
else:
    judge7, prevq = "樣本不足（只有一季）", "—"
r1, _ = s.table("C. 重判條件第 7 項（季頻金額速度連兩季低於同期供給）", ["項目", "值", "", "", "", "說明"], [
    ["最近一季（日曆季）", f"=A{QL}", None, None, None, ""],
    ["前一季（日曆季）", prevq, None, None, None, ""],
    ["判定", judge7, None, None, None,
     "觸發＝連兩季的錯配比中位數都小於 1。門檻每季 3 個序列是建置者預設（可撤回）；觸發表示覆蓋率惡化的訊號，是否構成錯配要再看起點覆蓋率（權威在 AI供應鏈）"],
], key_rows=(2,))
BC = r1
s.r += 1

latest = {}
for i, b in enumerate(bas):
    latest[b["id"]] = BA[0] + i
yago = {}
for i, b in enumerate(bas):
    y, m = map(int, b["季末"].split("-"))
    for j, c in enumerate(bas):
        if c["id"] == b["id"] and c["季末"] == f"{y - 1}-{m:02d}" and c["分母值"] and b["分母值"] and c["分母名稱"] == b["分母名稱"]:
            if latest[b["id"]] == BA[0] + i:
                yago[b["id"]] = BA[0] + j
rows = []
base = s.r + 2
cand = [sid for sid in dict.fromkeys(b["id"] for b in bas) if bas[latest[sid] - BA[0]]["計量類型"] in MONEY | {"營收占比"} and (bas[latest[sid] - BA[0]]["分母值"] or bas[latest[sid] - BA[0]]["計量類型"] == "營收占比") and bas[latest[sid] - BA[0]]["納入彙總"] == "是"]
best = {}
for sid in cand:                 # 每家公司只取最新一次揭露所在的序列（口徑改變後舊序列退場）
    b = bas[latest[sid] - BA[0]]
    if b["company"] not in best or b["季末"] > bas[latest[best[b["company"]]] - BA[0]]["季末"]:
        best[b["company"]] = sid
sids = [sid for sid in cand if sid in best.values()]
for i, sid in enumerate(sids):
    r, b = latest[sid], bas[latest[sid] - BA[0]]
    yr = yago.get(sid)
    rows.append([sid, b["company"], f"=E{r}", f"=K{r}", f"=IF(K{r}<1,\"<1%\",IF(K{r}<5,\"1–5%\",IF(K{r}<15,\"5–15%\",\">15%\")))",
                 (f"=K{yr}" if yr else "—"), b["同源"], b["指標"]])
if not rows:
    rows = [["（無）", "", "", "—", "—", "—", "", ""]]
r1, r2 = s.table("D. AI 營收滲透階段（Axis 頁量一；每家公司取最新一次揭露所在的序列）", ["序列 ID", "公司", "最新季末", "占比 %", "階段", "一年前占比 %", "供給端同源", "指標"], rows,
                 fmts=[None, None, None, "0.0", None, "0.0", None, None])
BD = (r1, r2)
s.note("占比的分子分母都由公司定義（AI 年化營收、合約值或 AI 影響營收對總營收），各家口徑不同，只能比階段、不能比水準；AI「影響」營收（例如含 AI 功能的整包產品）不是 AI 直接營收，會使占比偏高，見口徑備註。")
r1, _ = s.table("E. 籃子摘要", ["項目", "值", "", "", "", "說明"], [
    ["有占比的公司數（非同源，每家一個序列）", f'=COUNTIFS(G{BD[0]}:G{BD[1]},"<>是",D{BD[0]}:D{BD[1]},">=0")', None, None, None, ""],
    ["最新占比中位數（非同源）", f'=MEDIAN(IF((G{BD[0]}:G{BD[1]}<>"是")*ISNUMBER(D{BD[0]}:D{BD[1]}),D{BD[0]}:D{BD[1]}))', None, None, None, "各家口徑不同，只看量級"],
    ["同一批序列最新占比中位數", f'=IF(COUNT(F{BD[0]}:F{BD[1]})=0,"—",MEDIAN(IF((G{BD[0]}:G{BD[1]}<>"是")*ISNUMBER(F{BD[0]}:F{BD[1]})*ISNUMBER(D{BD[0]}:D{BD[1]}),D{BD[0]}:D{BD[1]})))', None, None, None, "只含一年前也有占比的序列；為可比，此列取它們的最新占比"],
    ["上列這批序列一年前的中位數", f'=IF(COUNT(F{BD[0]}:F{BD[1]})=0,"—",MEDIAN(IF((G{BD[0]}:G{BD[1]}<>"是")*ISNUMBER(F{BD[0]}:F{BD[1]}),F{BD[0]}:F{BD[1]})))', None, None, None, ""],
], fmts=[None, "0.0", None, None, None, None])
BE_ = r1
s.ws.cell(BE_, 2).number_format = "0"
for k in (1, 2, 3):
    c = s.ws.cell(BE_ + k, 2)
    c.value = ArrayFormula(c.coordinate, c.value)
s.r += 1

# ---------------------------------------------------------------- Subst（v0.2：替代面間接量）
sit = read_csv("subst_it.csv")
snr = read_csv("subst_nrr.csv")
s = Sheet("Subst", [14, 10, 10, 12, 8, 14, 10, 12, 10, 10, 12, 8, 40, 50, 50])
s.title("Subst｜替代面的間接量（觀察清單）", "AI 若替代人力，IT 服務公司應出現「營收成長、人數不長」，軟體公司的淨留存率應下降。數字取自 repo software_ai/ 個股模型的事實檔（facts_*.csv），本頁只換算不重估。TCS（FY2026）人數減 3.9%、美元營收大致持平（減 0.5%；盧比營收仍增），與「AI 替代人力」相容，也與需求疲弱相容；2026 年 4–9 月人數又回升 2.3%。")
rows = []
base = s.r + 2
for i, d in enumerate(sit):
    r = base + i
    prev = i and sit[i - 1]["公司"] == d["公司"] and d["可比前期"] == "是"
    rows.append([d["公司"], d["期間"], d["期末日"], num(d["員工數"]), d["員工單位"], num(d["營收"]), d["營收單位"], f"=F{r}/D{r}",
                 (f"=D{r}/D{r - 1}-1" if prev else "—"), (f"=F{r}/F{r - 1}-1" if prev else "—"), (f"=H{r}/H{r - 1}-1" if prev else "—"),
                 d["可比前期"], d["口徑"], d["出處員工"], d["出處營收"]])
r1, r2 = s.table("A. IT 服務與外包：人數、營收、每人營收（年度）", ["公司", "期間", "期末", "員工數", "單位", "營收", "單位", "每人營收（營收單位 ÷ 員工單位）", "人數年增", "營收年增", "每人營收年增", "與前一列可比", "口徑", "出處（員工）", "出處（營收）"], rows,
                 fmts=[None, None, None, "#,##0.0", None, "#,##0", None, "#,##0.000", "+0.0%;-0.0%", "+0.0%;-0.0%", "+0.0%;-0.0%", None, None, None, None])
SA = (r1, r2)
s.note("讀法：每人營收年增為正且人數年增低於營收年增，與「AI 提高交付效率」相容，但也與價格、匯率、產品組合、併購相容，分不出來。Fujitsu 出售子公司前後不可比；NRI 員工數只有一個時點。")
s.r += 1
rows = [[d["公司"], d["期間"], d["期末日"], num(d["淨留存率"]), d["口徑"], d["標記"], d["出處"]] for d in snr]
r1, r2 = s.table("B. 軟體公司淨留存率（%；公司定義）", ["公司", "期間", "期末", "淨留存率 %", "口徑", "標記", "出處"], rows, fmts=[None, None, None, "0.0", None, None, None])
SB = (r1, r2)
s.note("讀法：淨留存率是既有客戶的金額留存，低於 100% 表示既有客戶付得比去年少（席位流失或降價）。各家定義不同，只看各自的方向。資料庫裡有淨留存率的公司不多，Salesforce、ServiceNow、Adobe、SAP 等未揭露。")
s.r += 1

# ---------------------------------------------------------------- TokCal
s = Sheet("TokCal", [40, 14, 14, 14, 14, 14, 50])
s.title("TokCal｜token 層級校準與 token 橋試算", f"只量測，不進帳。層級與任務參數唯讀自 Tokenomics：{TKV}。")
tiers = ["Luna", "Terra", "Sol", "Astra"]
rows = []
base = s.r + 2
for i, t in enumerate(tiers):
    r = base + i
    rows.append([t, TKI[f"IF_PriceRef_{t}"]["values"], f"=B{r}/$B${base + 2}", TKI[f"IF_MixPaid_{t}"]["values"], TKI[f"IF_MixFree_{t}"]["values"],
                 f"=D{r}*(1-$B${base + 5})+E{r}*$B${base + 5}", "參考請求混合有效單價；IFC_Conf＝B（情境、相對比較）"])
rows.append(["合計／加權 Sol 當量係數", None, None, f"=SUMPRODUCT(D{base}:D{base + 3},$C{base}:$C{base + 3})", f"=SUMPRODUCT(E{base}:E{base + 3},$C{base}:$C{base + 3})",
             f"=SUMPRODUCT(F{base}:F{base + 3},$C{base}:$C{base + 3})", "1 個混合 token 相當於幾個 Sol token（以價格比為品質權重）"])
rows.append(["免費占服務 IF_FreeShare", TKI["IF_FreeShare"]["values"], None, None, None, None, "第 0 層參考值；IFC_Conf＝B"])
r1, r2 = s.table("1. 層級校準：以 Sol 為基準的當量係數（價格比）", ["層級", "IF_PriceRef（$/M）", "對 Sol 的價格比", "付費組合 IF_MixPaid", "免費組合 IF_MixFree", "加權組合", "說明"], rows,
                 fonts=[None, f_link, None, f_link, f_link, None, None], fmts=[None, "0.0000", "0.000", "0.00", "0.00", "0.000", None], key_rows=(4,))
assert r1 == base
T1 = base
s.note("校準基礎採價格比（市場對品質的定價）。另一種基礎是任務成功率比（見第 3 段的列），兩者差距本身就是不確定性。組合比例是 OpenAI 口徑，套到其他供應商屬 Analogy。")
s.r += 1

tasks = ["一般聊天", "推理聊天", "單代理（工具迴圈）", "多代理研究", "Coding agent（長程）"]
fr, ca, de, ln = (TKI[k]["values"] for k in ("IF_TaskTokFresh", "IF_TaskTokCached", "IF_TaskTokDec", "IF_TaskLen"))
su = {t: TKI[f"IF_TaskSucc_{t}"]["values"] for t in tiers}
rows = []
base = s.r + 2
for i, t in enumerate(tasks):
    r = base + i
    rows.append([t, f"={fr[i]}+{ca[i]}+{de[i]}", ln[i], su["Sol"][i], f"=B{r}/D{r}/C{r}", su["Luna"][i] / su["Sol"][i], "每次嘗試 token＝新鮮輸入＋快取輸入＋decode；任務 token 數 IFC_Conf＝B"])
r1, r2 = s.table("2. 任務參數：每個「人類等效工時」要多少 Sol token", ["任務型態", "每次嘗試 token", "人類完成時間（小時）", "Sol 成功率", "每成功等效工時的 token", "Luna 對 Sol 成功率比", "說明"], rows,
                 fonts=[None, f_link, f_link, f_link, None, f_link, None], fmts=[None, "#,##0", "0.00", "0.000", "#,##0", "0.00", None])
T2 = base
s.note("第 6 欄是另一種品質校準基礎（成功率比）：一般聊天時 Luna 接近 Sol，長程任務時不到一半；價格比則固定約 0.05。任務越長，兩種基礎差越多。")
s.r += 1

r1, _ = s.table("3. token 橋試算：某一筆公開 token 量相當於多少知識工作工時", ["輸入", "值", "單位", "", "", "標記", "說明"], [
    ["公開 token 量（Google 全產品，每月）", "=BR_GoogleTok", "兆 token／月", None, None, "Interested-party", "未校準、未分層級；含搜尋摘要等嵌入式與免費使用"],
    ["知識工作總工時（全球，每月）基準", "=BR_KWHours", "十億小時／月", None, None, "Assumed", "區間 96–192"],
], fmts=[None, "#,##0", None, None, None, None, None])
T3 = r1
mixes = [("未校準（全部當 Sol）", "1"), ("付費組合", f"$D${T1 + 4}"), ("加權組合", f"$F${T1 + 4}"), ("免費組合", f"$E${T1 + 4}")]
rows = []
base = s.r + 2
for i, t in enumerate(tasks):
    r = base + i
    rows.append([t] + [f"=$B${T3}*1000*{k}/$E${T2 + i}/$B${T3 + 1}" for _, k in mixes] + [None, "token（兆→十億）× Sol 當量係數 ÷ 每等效工時 token ÷ 總工時"])
r1, r2 = s.table("AI 等效工時 ÷ 知識工作總工時（列：假設全部是該任務型態；欄：層級組合）", ["任務型態"] + [m for m, _ in mixes] + ["", "算式"], rows,
                 fmts=[None, "0.0%", "0.0%", "0.0%", "0.0%", None, None])
T4 = (r1, r2)
r1, _ = s.table("試算結論", ["項目", "值", "", "", "", "標記", "讀法"], [
    ["最低讀數（含工時假設高端）", f"=MIN(B{T4[0]}:E{T4[1]})*BR_KWHours/BR_KWHoursHi", None, None, None, "Derived（含 Assumed）", "上表最低值，再換用工時區間高端"],
    ["最高讀數（含工時假設低端）", f"=MAX(B{T4[0]}:E{T4[1]})*BR_KWHours/BR_KWHoursLo", None, None, None, "Derived（含 Assumed）", "上表最高值，再換用工時區間低端；超過 100% 表示該組合不可能成立"],
    ["最高 ÷ 最低", f"=B{{r}}/B{{q}}", None, None, None, "Derived", "區間寬度（層級、任務型態、工時假設三者合計）"],
    ["其中單是層級校準造成的倍數", f"=$D${T1 + 4}/$E${T1 + 4}", None, None, None, "Derived", "付費組合係數 ÷ 免費組合係數：不校準層級，token 量可差這麼多倍"],
], fmts=[None, "0.0%", None, None, None, None, None], key_rows=(2, 3))
s.ws.cell(r1 + 2, 2).value = f"=B{r1 + 1}/B{r1}"
s.ws.cell(r1 + 2, 2).number_format = '#,##0"x"'
s.ws.cell(r1 + 3, 2).number_format = '0.0"x"'
T5 = r1
s.note("結論：最高與最低讀數相差約 80 倍（見上表；只含層級與任務型態時約 41 倍；v0.4 改讀 Tokenomics v22.3 後 Astra 對 Sol 的價格比由 5.1 降為 4，兩個倍數都比 v0.3 小），token 換等效工時目前不能當上游對帳點。要可用，必須先有三個輸入：該筆 token 的層級組合、任務型態組合、免費與嵌入式占比。這三項權威在 AI供應鏈。")

# ---------------------------------------------------------------- Axis
s = Sheet("Axis", [10, 22, 34, 44, 40, 40])
s.title("Axis｜分類軸", "主軸是營收單位五原型（repo software_ai/unit_economics/）；次產業保留為標籤。每個原型對應一個要看的滲透指標。")
s.table("五原型 × 滲透指標", ["原型", "營收單位", "滲透率上升時營收怎麼動", "對應的滲透指標", "本檔現有資料", "缺的輸入"], [
    ["S", "按席位", "人頭被替代則席位下降；AI 附加則單價上升", "該職能的 AI 工時占比 → 席位附加率、席位流失", "E3（全體與 22 個職業，見下表）、E4 Copilot 附加率、Basket 頁 AI ARR", "公司層級席位數（多數不揭露）"],
    ["L", "按人力（IT 服務、外包）", "交付工時被自動化，價格保留率決定營收", "企業端強度（輔助工時、節省工時）", "E3、R1；Subst 頁 IT 服務人數與每人營收", "價格保留率（不揭露）"],
    ["A", "按廣告", "AI 提升轉換則受益；查詢被 AI 分流則受損", "平台 AI 廣告產品占比（暫代）", "C10 Meta", "AI 回答占搜尋查詢比（Google 不揭露；第三方點擊流未查）"],
    ["U", "按用量", "代理人工作負載使用量上升", "代理人 token 占比、Sol 當量 token 量", "E8 OpenRouter（單一平台）", "各公司揭露的 token 或用量（送 AI供應鏈 登錄）"],
    ["P", "按防護範圍", "代理身分數增加則防護面積擴大", "待定", "無", "AI 代理數量或攻擊面的公開計數（分不出來）"],
])
s.table("附加軸與量測欄", ["編號", "軸", "分級", "判斷依據", "用途", "狀態"], [
    ["附一", "被直接替代風險", "高／中／低", "主要產品或交付是否被模型繞過；是否按人頭計價；是否掌握記錄或流程（規則經專案負責人 2026-12-02 確認）", "與原型並列，回答「會不會被模型取代」", "v0.3：30 家逐家分級，見本頁「附一」表"],
    ["量一", "AI 營收滲透階段", "<1%／1–5%／5–15%／>15%", "公司揭露（金額層籃子）", "量測結果，隨財報移動", "Basket 頁 D 段"],
    ["量二", "推論成本吸收能力", "毛利率、推論成本占營收成本比", "財報；多數公司不揭露", "量測結果", "缺口"],
])

OCC = read_csv("occupations.csv")
ARCH = {1: "S", 2: "S、L", 3: "S、L", 4: "S", 5: "S", 7: "S", 9: "S、A", 16: "S", 17: "S、L"}
tsl = lambda iid, p: f'SUMIFS(TS!$D:$D,TS!$A:$A,"{iid}",TS!$C:$C,"{p}")'
rows = []
base = s.r + 2
for i, o in enumerate(OCC):
    r = base + i
    n = int(o["n"])
    a = f"OCC_AS_{n:02d}" if o["輔助工時代號"] else None
    rows.append([o["職業"], f"={tsl(f'OCC_TS_{n:02d}', '2025Q3')}", f"={tsl(f'OCC_TS_{n:02d}', '2026Q3')}", f"=C{r}-B{r}",
                 (f"={tsl(a, '2026Q3')}" if a else "—"), f"=C{r}/{tsl('R1_RPS_TS', '2026Q3')}", ARCH.get(n, "—"), o["節省工時代號"] + ("、" + o["輔助工時代號"] if a else "")])
r1, r2 = s.table("職能別：22 個職業的節省工時與輔助工時（%；聯準即時人口調查，FRED 2026-10-20 版本）", ["職業", "節省工時 2025Q3", "節省工時 2026Q3", "年變動（百分點）", "輔助工時 2026Q3", "節省工時對全體倍數 2026Q3", "對應原型（建置者預設，可撤回）", "FRED 代號"], rows,
                 fmts=[None, "0.00", "0.00", "+0.00;-0.00", "0.00", '0.00"x"', None, None])
OCCR = (r1, r2)
s.note("對應原型：S＝該職業以桌面軟體與席位為主；L＝IT 服務與外包交付的主要職能；A＝內容與媒體。對應是建置者預設（可撤回），只用來指出哪些職業的變化與哪個原型有關。管理職業沒有輔助工時序列（FRED 清單未見）。職業別樣本小、單季波動大，年變動只看方向。")

SR = read_csv("subst_risk.csv")
rows = []
base = s.r + 2
for i, d in enumerate(SR):
    r = base + i
    rows.append([d["代號"], d["公司"], d["主要原型"], num(d["R1"]), num(d["R2"]), num(d["R3"]), f"=D{r}+E{r}-F{r}",
                 f'=IF(G{r}>=2,"高",IF(G{r}=1,"中","低"))', d["地位表AI方向"], d["期間"], d["查證"], d["翻轉條件"], d["R1依據"], d["R2依據"], d["R3依據"], d["備註"]])
r1, r2 = s.table("附一：被模型直接替代的暴露（逐家；規則經專案負責人 2026-12-02 確認）", ["代號", "公司", "主要原型", "R1 產品或交付被模型繞過", "R2 計價綁人頭", "R3 掌握記錄或流程（減項）", "分數", "等級", "地位表 AI 方向（判斷）", "期間", "查證", "翻轉條件", "R1 依據", "R2 依據", "R3 依據", "備註"], rows,
                 fonts=[None, None, None, f_in, f_in, f_in] + [None] * 10, fmts=[None, None, None, "0", "0", "0", "0"] + [None] * 9)
SRR = (r1, r2)
s.note("規則（專案負責人 2026-12-02 確認）：分數＝R1＋R2－R3；2 以上為高、1 為中、0 以下為低。R1＝主要營收的產品或交付被模型繞過：軟體與平台公司要有 repo 明文指出某模型或 AI 產品直接交出同樣產出（席位使用者的工作被代理完成不算，那屬 R2 的暴露）；按人力交付的服務公司看交付的工作本身能否由模型完成。R2＝主要營收按人、席位、受保護使用者或人力工時計價（看實際計價，不看原型標籤）。R3＝repo 明文寫出記錄系統、交易或合規流程引擎、專有資料，且屬最大分部或過半營收；由用戶規模推論的網路效果不算。R1 不要求量化。依據只限 repo：地圖公司檔案的句子須在其標示的出處裡找得到才算，找不到或未標出處者不算，標〔外部・未經本專案檢核〕者不算；服務公司的 R1 以交付工作類別判定（同型公司一致套用）。期間取最新可得的完整分部拆分。沒有依據給 0，查證欄標「未找到」並寫翻轉條件。等級是替代暴露（含按人頭計價），不是 AI 淨效果，也不進任何計算。")
r1, _ = s.table("附一摘要", ["等級", "家數", "", "", "", "說明"], [
    ["高", f'=COUNTIF(H{SRR[0]}:H{SRR[1]},"高")', None, None, None, ""],
    ["中", f'=COUNTIF(H{SRR[0]}:H{SRR[1]},"中")', None, None, None, ""],
    ["低", f'=COUNTIF(H{SRR[0]}:H{SRR[1]},"低")', None, None, None, ""],
    ["等級高但地位表方向為受益", f'=COUNTIFS(H{SRR[0]}:H{SRR[1]},"高",I{SRR[0]}:I{SRR[1]},"受益")', None, None, None, "兩個判斷不一致的家數，逐家見上表"],
], fmts=[None, "0", None, None, None, None])
SRS = r1

# ---------------------------------------------------------------- TS
s = Sheet("TS", [18, 40, 16, 12, 16, 16, 50])
s.title("TS｜時間序列", "長表；一列一個觀測值。")
TSR = s.table("觀測值", ["ID", "序列", "期間", "值", "單位", "標記", "來源"], [[t["id"], t["序列"], t["期間"], num(t["值"]), t["單位"], t["標記"], t["來源"]] for t in ts],
        fmts=[None, None, None, "#,##0.00", None, None, None])

# ---------------------------------------------------------------- Gaps
s = Sheet("Gaps", [34, 50, 22, 12, 50])
s.title("Gaps｜缺口、沒查的題目、重判條件")
s.table("優先補的缺口（v0.2 更新）", ["缺口", "缺的輸入", "性質", "優先", "下一步"], [
    ["季頻 AI 營收籃子的覆蓋", "每季有可比序列的公司只有一到三家；Microsoft 2026-09 季未更新 Copilot 席位（CFO：本季不揭露）、Salesforce FY27Q3（2026-10 季）新聞稿與法說都未揭露 Agentforce ARR 與 Agentforce＋Data 360 ARR（改報 Agentic Work Units 7.2 billion〔口徑擴大、前兩季重述〕與 AI 產品 bookings 年增 180%）、Accenture 於 FY26Q1 法說宣布該季為最後一次單獨揭露、Datadog 2025Q4 未揭露占比（公司未宣布停止）；HubSpot、Intuit 只揭露客戶數（已入表，不計金額速度），Atlassian 只揭露用戶數（未入表），SAP 只揭露含 AI 的訂單占比", "部分沒找到、部分分不出來（公司不揭露）", "一", "每季財報後補新一季；把已揭露 AI ARR 的公司加進來；Adobe FY26Q4 改報全年 AI-first 營收（超過 4.5 億美元）、ServiceNow 2026Q3 未給 AI ACV 存量，兩家序列中斷"],
    ["籃子來源的殘餘查證", "第二輪逐列對原文約 70 個數字相符；未查：Accenture 2025-02 AI 營收、HubSpot 其餘列、Intuit 2025-10；Workday FY27Q2 只有第三方逐字稿", "沒查（都不進彙總）", "三", "下次財報季補"],
    ["企業金額的獨立路徑", "不靠供應商自報的企業 AI 支出；軟體與 IT 支出分母", "沒找到", "二", "Ramp 每員工支出 × 企業數與員工數"],
    ["替代面：淨留存率覆蓋", "Salesforce、ServiceNow、Adobe、SAP 等不揭露淨留存率；IT 服務公司有可比年度的是 Accenture、Cognizant、TCS（Fujitsu 只有 FY2022）", "分不出來（不揭露）", "二", "改看續約率、席位數揭露與 IT 服務每人營收；替代風險軸已於 v0.3 逐家分級（Axis 頁附一）"],
    ["韓國全產業企業使用率", "統計廳全產業口徑未見；只有數位產業調查", "沒找到", "三", ""],
    ["應用公司的推論成本", "逐家推論成本占營收成本比", "分不出來（多數不揭露）", "二", "只能由單位經濟模型反推區間"],
    ["實現率", "節省的工時轉成產出或成本下降的比例", "分不出來（無公開量測）", "二", "以產業別生產力與節省工時的相關作間接證據"],
    ["AI 回答占搜尋查詢比", "第三方點擊流或瀏覽面板", "沒找到（Google 自身資料分不出來）", "三", "廣告原型暫用 Meta 占比"],
    ["代理人部署量", "具代表性的代理人數或執行次數", "分不出來", "三", "只有單一平台的 token 占比"],
    ["抽樣誤差", "聯準調查工時題的標準誤；工作使用率 2026-11 標準誤約 1.02 個百分點、BTOS 約 0.35（第二來源計算）", "部分找到", "三", "工作使用率兩季共降 7 個百分點，遠大於抽樣誤差；工時題仍無法判斷"],
])

s.table("重判條件（出現時回來改本檔）", ["編號", "條件", "現況", "影響", ""], [
    ["1", "歐盟 2026 年企業 AI 使用率年增低於 3 個百分點", "已發布、未觸發：2026 年 32.5%，比前一年多 12.5 個百分點（2026-12-15）", "「企業觸及仍快速上升」要改寫", None],
    ["2", "BTOS 再改問法，或微軟擴散報告改口徑後美國數字跳升超過 5 個百分點", "未發生", "觸及層主指標重選", None],
    ["3", "微軟停止揭露 Copilot 席位，或組合方案占席位過半", "部分出現：2026-09 季公司表示本季不更新席位數（CFO 原話：本季不揭露，未表示永久停止）；下一季仍不更新即觸發", "席位附加率作廢，改用營收；v0.2 已把 Copilot 移到 Ladder 同源欄", None],
    ["4", "兩家以上大型軟體公司揭露席位數淨減少", "未發生", "席位流失由觀察清單升為正式指標", None],
    ["5", "工時滲透率連兩季不升而 token 仍倍增", "已觸發：2026Q3 5.31、2026Q4 4.71，連兩季低於 2026Q2 的 6.27（token 的最新可比讀數停在 2026-05，近一年 6.67 倍）；同期 Gallup 使用率仍上升，成因分不出來", "觸發時提高用量原型權重；成因仍須代理人部署量佐證", None],
    ["6", "打平實現率（S2 口徑）降到 50% 以下，或企業層 EBIT 貢獻占比明顯上升", "打平實現率見 Closure；EBIT 貢獻占比持平", "「未閉環」的判讀要改", None],
    ["7", "季頻金額速度（年化）連兩季低於同期供給年化倍數（Velocity 頁 B 段的算法：年底值內插、同起訖月）", "v0.2 起由 Basket 頁 C 段判定；2026 年各季錯配比中位數大於 1，但每季序列數多數不足 3，判定為樣本不足", "覆蓋率惡化的訊號，是否構成錯配要再看起點覆蓋率；送 AI供應鏈", None],
])
s.table("停損點", ["題目", "決定", "", "", ""], [
    ["觸及層再找更多來源", "停。口徑差約 3 倍已知，新來源改變結論的機率低；研究時間放在金額層籃子、回報層與替代面。整體使用率若連兩季下降則重開（2026Q4 整體使用率 61.0%，未下降；下降的是工作使用率）", None, None, None],
])

# ---------------------------------------------------------------- Decisions
s = Sheet("Decisions", [6, 30, 54, 50])
s.title("Decisions｜決策紀錄", "決策者：專案負責人，2026-12-01。七題皆採建議預設；依據為兩版定義的匿名比對。")
s.table("定義與追蹤", ["編號", "題目", "決定", "理由"], [
    [1, "定義架構", "三層（觸及、強度、金額），企業與消費各一組；替代只列觀察清單", "三層是兩版共識；替代層沒有可追蹤資料"],
    [2, "企業端與消費端怎麼切", "按誰付錢", "直接對到軟體公司營收"],
    [3, "Ramp 與 Anthropic 指數的地位", "Ramp 當第二路徑；Anthropic 指數當背景參考", "都是單一利害方資料"],
    [4, "消費端觸及的主指標", "官方調查為主（Pew 年度、聯準季度）；公司自報的活躍用戶只當上限", "活躍用戶由公司自選時點揭露"],
    [5, "上下游怎麼對帳", "金額橋與席位橋；滲透率不進帳。token 換等效工時先做只量測的試算", "token 成長遠快於人頭成長，來源分不出來；試算見 TokCal"],
    [6, "分類軸", "五原型為主軸，加替代風險軸與兩個量測欄；次產業留作標籤；先並列一版", "五原型已在 repo"],
    [7, "優先補的缺口", "職能別工時、替代面間接量、韓國與印度官方使用率", "見 Gaps"],
])
s.table("建置者提出、專案負責人 2026-12-02 07:54 確認照預設的事項", ["編號", "項目", "內容", "理由"], [
    ["a", "新增「回報」層與 Closure 頁", "節省工時、企業層回報調查、回報倍數的成立條件", "三層只量採用與投入，量不到回報；要檢驗閉環必須有這一層"],
    ["b", "token 層級校準採價格比", "以 Tokenomics IF_PriceRef 對 Sol 的比當品質權重；成功率比並列", "價格比可直接由快照計算；已確認以價格比為主、成功率比並列"],
    ["e", "Velocity 加「端」欄與消費端金額兩列（v0.1.2）", "ChatGPT 付費訂閱、Meta Advantage+ 年化營收；C 段改為「端 × 計量」分格。專案負責人 2026-12-02 觀察到大於 1 的都與企業相關，08:04 指示加入", "原表沒有消費端金額指標，「企業」與「金額」兩個解釋分不開"],
    ["d", "新增 Velocity 頁（v0.1.1）", "需求端年化倍數與加速度，對 Wattonomics 的供給端上線 GW 倍數；專案負責人 2026-12-01 18:35 同意", "滲透的速度決定收支錯配能否收斂；新雲逐家的合約與債務帳仍在 AI供應鏈"],
    ["c", "不另開 repo", "放在 company-models 的 software_ai/adoptonomics/；網頁發布到站上 software_ai/adoptonomics/", "沿用路徑歸屬、CI、Tokenomics 取數工具與既有發布流程"],
])
s.table("v0.2–v0.5 建置者預設（可撤回；專案負責人未另指示即照此）", ["編號", "項目", "內容", "理由"], [
    ["f", "籃子只登錄公司揭露的實績", "目標值、指引不入表；未揭露的季度不補估；原文為「超過 X」者照 X 登錄並標下限", "證據到哪裡就判斷到哪裡"],
    ["g", "口徑改變就切新序列", "改名或擴大範圍（ServiceNow、Salesforce、Accenture、Datadog）後另起序列 ID，速度只在同一序列內計算", "跨口徑相比會把範圍擴大算成成長"],
    ["h", "每家每季只進一個序列", "同一公司多個 AI 指標時，以「納入彙總」欄選一個；重疊者（Salesforce 含 Data 360、Workday 新增 ACV、Accenture 新簽約）不進彙總", "避免同一公司重複計數"],
    ["i", "雲端大廠列為供給端同源", "Microsoft 的 AI 業務與 Copilot 列出但不進籃子彙總", "與供給端是同一批公司的帳，不是需求端的獨立路徑"],
    ["j", "重判條件第 7 項的門檻", "每個日曆季至少 3 個序列才判定", "一兩家公司的季變動雜訊太大"],
    ["g2", "例外：公司自己以同一序列給出環比者不切", "Workday 的 AI ARR 稱呼逐季不同；FY27Q1 起公司逐季給環比（FY27Q2 up over 20%、FY27Q3 nearly 25%），FY27Q1–Q3 保留為單一序列；FY26Q4 未給環比，另立序列", "公司本身的環比是口徑可比的最好證據；第二輪來源核對確認"],
    ["k", "AI 營收滲透階段取每家最新一次揭露所在的序列", "Datadog 的 AI 原生客戶占比不是 AI 產品營收，不進中位數", "階段是量測結果，不能把不同概念放在一起"],
    ["l", "職業對應原型", "22 個職業對到 S／L／A 原型（Axis 頁）", "只用來指出哪些職業與哪個原型有關，不進計算"],
    ["m", "Ladder 企業金額主指標改為 Salesforce", "ServiceNow 2026 年改口徑後沒有可比前值；Salesforce Agentforce ARR 有同口徑的兩期", "主指標要有可比前值才能判方向"],
    ["n", "替代風險軸規則（v0.3；專案負責人 2026-12-02 20:15 確認三項）", "R1 讀作「產品或交付被模型繞過」（不含席位使用者被代理取代）；R2 看實際計價單位；R3 須為最大分部或過半營收的特徵且 repo 明文，推論型網路效果不算；無依據給 0 並列翻轉條件。核對後補充：R1 不要求量化；地圖公司檔案的句子須在所標出處找得到才算；服務公司 R1 依交付工作類別一致判定；期間取最新可得完整分部拆分", "獨立核對發現第一版混用 R1 兩種讀法、R2 與原型不一致、R3 無門檻，影響 12 家；三項交專案負責人裁定"],
    ["o", "同期供給倍數改用同一涵蓋範圍（v0.4；AI供應鏈 2026-12-04 建議，專案負責人同日同意）", "每年倍數＝（前一年底上線 GW＋當年新增毛額）÷ 前一年底上線 GW，逐年連乘成鏈結指數後在年內等比內插；只讀 Wattonomics 快照的 WIF_MktGW_YE_*、WIF_MktGW_Add_*，不另估", "2025 年底值含當年才納入統計的既有存量（涵蓋範圍擴大），年底值相除 3.93 倍，同一涵蓋範圍 2.47 倍；用前者會低估 2025 年各期的錯配比。2026 年起兩者相同。已對 Wattonomics v0.3.9 活頁簿 Players 頁確認 2025 年新增毛額只來自 2024 年底已涵蓋的玩家；新納入玩家當年成長未知，另列下限敏感度 1.60（A 段第 10 欄）"],
    ["p", "模型商營收直接讀兩家個股模型的來源表（v0.5）", "vendor_refs.csv 只存指標（檔案與來源 id），值在建置時讀出；本檔不抄值、不重估", "模型公司的數字以個股模型為唯一來源；先前本檔完全沒有模型商營收，才會得出「營收沒有跟上用量」的錯誤推論"],
    ["q", "員工端使用率加入 Gallup 作第二來源（v0.5）", "聯準調查與 Gallup 方向相反時兩個都列、不取平均、不下結論", "聯準調查連兩季下降，單看它會把可能的調查雜訊寫成需求反轉"],
    ["r", "籃子加入 TCS 與快手可靈；Thomson Reuters、美圖登錄但不進中位數（v0.5）", "整筆算入既有產品的（Thomson Reuters）與本業就是 AI 應用的（美圖）不進中位數", "前者不是新增的 AI 營收，後者不是既有軟體公司"],
])

# ---------------------------------------------------------------- Checks
s = Sheet("Checks", [8, 60, 16, 12, 50])
s.title("Checks｜核對", "全部以公式計算；結果欄為 OK 或 NG。")
i1, i2 = IN_ROWS
b1, b2 = BR_ROWS
tags = '{"Verified","Interested-party","Derived","Analogy","Assumed"}'
chk = [
    ["K1", "In：每列都有標記，且是五種之一", f"=SUMPRODUCT(--ISNUMBER(MATCH(In!O{i1}:O{i2},{tags},0)))", f"=ROWS(In!O{i1}:O{i2})", "標記數＝列數"],
    ["K2", "In：每列都有網址", f'=COUNTIF(In!U{i1}:U{i2},"http*")', f"=ROWS(In!U{i1}:U{i2})", ""],
    ["K3", "In：Analogy 或 Assumed 不得作主指標", f'=SUMPRODUCT((LEFT(In!E{i1}:E{i2},3)="主指標")*((In!O{i1}:O{i2}="Assumed")+(In!O{i1}:O{i2}="Analogy")))', 0, ""],
    ["K4", "In：最新值都是數字", f"=COUNT(In!G{i1}:G{i2})", f"=ROWS(In!G{i1}:G{i2})", ""],
    ["K5", "In：ID 不重複", f"=SUMPRODUCT(1/COUNTIF(In!A{i1}:A{i2},In!A{i1}:A{i2}))", f"=ROWS(In!A{i1}:A{i2})", ""],
    ["K6", "Ladder：值欄沒有錯誤", f"=SUMPRODUCT(--ISERROR(Ladder!D{LAD_ROWS[0]}:K{LAD_ROWS[1]}))", 0, ""],
    ["K7", "TokCal：付費組合合計 1", f"=ROUND(SUM(TokCal!D{T1}:D{T1 + 3}),6)", 1, "四層級合計"],
    ["K8", "TokCal：免費組合合計 1", f"=ROUND(SUM(TokCal!E{T1}:E{T1 + 3}),6)", 1, ""],
    ["K9", "TokCal：Sol 對 Sol 的價格比為 1", f"=TokCal!C{T1 + 2}", 1, ""],
    ["K10", "Bridge：原始輸入都是數字", f"=COUNT(Bridge!C{b1}:C{b2})", f"=ROWS(Bridge!C{b1}:C{b2})", ""],
    ["K11", "Closure：回報倍數格為正數", f"=COUNTIF(Closure!B{GRID[0]}:D{GRID[1]},\">0\")", 12, "4 × 3"],
    ["K12", "Closure：打平實現率與倍數互為倒數（S2、ρ＝100%）", f"=ROUND(Closure!B{BE + 1}*Closure!C{GRID[1]},6)", 1, "防空轉"],
    ["K13", "Velocity：年化倍數都是正數", f"=COUNTIF(Velocity!K{VB[0]}:K{VB[1]},\">0\")", f"=ROWS(Velocity!K{VB[0]}:K{VB[1]})", ""],
    ["K14", "Velocity：每列間隔月為正（本期晚於前期）", f"=SUMPRODUCT(--(((Velocity!F{VB[0]}:F{VB[1]}-Velocity!I{VB[0]}:I{VB[1]})*12+Velocity!G{VB[0]}:G{VB[1]}-Velocity!J{VB[0]}:J{VB[1]})>0))", f"=ROWS(Velocity!K{VB[0]}:K{VB[1]})", "只抓順序顛倒；年月填錯但順序正確抓不到"],
    ["K15", "Velocity：Copilot 列（2025-12 至 2026-06）的同期供給倍數等於 2026 年底口徑倍數", f"=ROUND(Velocity!L{VB[0] + [v["id"] for v in vel].index("V_SEATS")}-Velocity!C{R26},9)", 0, "檢查內插沒有錯年"],
    ["K16", "Velocity：本期、前期、再前期都取到值（非 0）", f"=COUNTIF(Velocity!E{VB[0]}:E{VB[1]},\">0\")+COUNTIF(Velocity!H{VB[0]}:H{VB[1]},\">0\")+COUNTIF(Velocity!N{VB[0]}:N{VB[1]},0)", f"=2*ROWS(Velocity!K{VB[0]}:K{VB[1]})", "再前期不得為 0"],
    ["K17", "TS：同一 ID 與期間不重複（SUMIFS 不會重複加總）", f"=SUMPRODUCT(--(COUNTIFS(TS!A{TSR[0]}:A{TSR[1]},TS!A{TSR[0]}:A{TSR[1]},TS!C{TSR[0]}:C{TSR[1]},TS!C{TSR[0]}:C{TSR[1]})=1))", f"=ROWS(TS!A{TSR[0]}:A{TSR[1]})", ""],
    ["K18", "Basket：有速度的列年化倍數為正", f'=COUNTIF(Basket!M{BA[0]}:M{BA[1]},">0")', f'=COUNT(Basket!L{BA[0]}:L{BA[1]})', "有間隔月的列數"],
    ["K19", "Basket：間隔月皆為正（同序列依季末排序）", f'=COUNTIF(Basket!L{BA[0]}:L{BA[1]},">0")', f'=COUNT(Basket!L{BA[0]}:L{BA[1]})', ""],
    ["K20", "Basket：序列 ID＋季末不重複", f"=SUMPRODUCT(--(COUNTIFS(Basket!A{BA[0]}:A{BA[1]},Basket!A{BA[0]}:A{BA[1]},Basket!E{BA[0]}:E{BA[1]},Basket!E{BA[0]}:E{BA[1]})=1))", f"=ROWS(Basket!A{BA[0]}:A{BA[1]})", "Velocity 以 SUMIFS 取值，重複會加總"],
]
rows = [c[:4] + [f'=IF(C{s.r + 2 + i}=D{s.r + 2 + i},"OK","NG")'] + [c[4]] for i, c in enumerate(chk)]
r1, r2 = s.table("核對項", ["編號", "項目", "實際", "應為", "結果", "說明"], rows, fmts=[None, None, "0.######", "0.######", None, None])
s.ws.column_dimensions["F"].width = 30
s.r += 0
s.table("彙總", ["項目", "值", "", "", ""], [
    ["核對項數", f"=ROWS(E{r1}:E{r2})", None, None, None],
    ["NG 數", f'=COUNTIF(E{r1}:E{r2},"NG")', None, None, None],
])
define("CHK_Total", f"Checks!$B${s.r - 3}")
define("CHK_NG", f"Checks!$B${s.r - 2}")

# ---------------------------------------------------------------- 具名範圍（HTML 與核對程式取用）
define("OUT_TokGrowth", f"Closure!$D${A1}")
define("OUT_GapTokVsHours", f"Closure!$B${GAPR + 1}")
define("OUT_GapTokVsUsers", f"Closure!$B${GAPR}")
define("OUT_SavedValue", f"Closure!$B${B1 + 2}")
define("OUT_BreakevenS1", f"Closure!$B${BE}")
define("OUT_BreakevenS2", f"Closure!$B${BE + 1}")
define("OUT_BreakevenS3", f"Closure!$B${BE + 2}")
define("OUT_CMvsAllPrev", f"Closure!$D${CV + 1}")
define("OUT_CMvsAllLast", f"Closure!$E${CV + 1}")
define("OUT_MGvsAllLast", f"Closure!$E${CV + 2}")
define("OUT_BreakevenK", f"Closure!$B${BE + 3}")
define("OUT_SupplyYE2026", f"Velocity!$C${R26}")
define("OUT_SupplyAvg2026", f"Velocity!$E${R26}")
define("OUT_VelN", f"Velocity!$B${VC}")
define("OUT_VelAbove", f"Velocity!$B${VC + 1}")
define("OUT_VelMedian", f"Velocity!$B${VC + 2}")
define("OUT_VelMismMedian", f"Velocity!$B${VC + 3}")
define("OUT_VelNonMoneyMax", f"Velocity!$B${VC + 4}")
define("OUT_EntNonMax", f"Velocity!$F${VQ}")
define("OUT_EntMoneyMin", f"Velocity!$D${VQ + 1}")
define("OUT_EntMoneyN", f"Velocity!$C${VQ + 1}")
define("OUT_ConNonMax", f"Velocity!$F${VQ + 2}")
define("OUT_ConMoneyMax", f"Velocity!$F${VQ + 3}")
define("OUT_ConMoneyN", f"Velocity!$C${VQ + 3}")
define("OUT_PerFirm", f"Velocity!$B${VC + 7}")
define("OUT_EntMoneyMinAlt", f"Velocity!$B${VC + 8}")
define("OUT_TokMism", f"Velocity!$B${VC + 9}")
define("OUT_VelMonet", f"Velocity!$B${VC + 5}")
define("OUT_VelMonetLo", f"Velocity!$B${VC + 6}")
define("OUT_TokMin", f"TokCal!$B${T5}")
define("OUT_TokMax", f"TokCal!$B${T5 + 1}")
define("OUT_TokSpread", f"TokCal!$B${T5 + 2}")
define("OUT_TierSpread", f"TokCal!$B${T5 + 3}")
define("OUT_SolEqPaid", f"TokCal!$D${T1 + 4}")
define("OUT_SolEqFree", f"TokCal!$E${T1 + 4}")
define("OUT_SolEqMix", f"TokCal!$F${T1 + 4}")

define("OUT_VendorQ", f"Vendors!$C${VD}")
define("OUT_VendorEntQ", f"Vendors!$C${VD + 1}")
define("OUT_VendorEntRR", f"Vendors!$C${VD + 3}")
define("OUT_MenloVsVendorQ", f"Vendors!$C${VD + 5}")
define("OUT_MenloVsVendorRR", f"Vendors!$C${VD + 6}")
define("OUT_AntYoY", f"Vendors!$C${VD + 8}")
define("OUT_OaiYoY", f"Vendors!$C${VD + 9}")

# ---------------------------------------------------------------- _layout（供 HTML 讀；隱藏）
ws = wb.create_sheet("_layout")
ws.append(["sheet", "kind", "r1", "r2", "ncols", "title"])
for row in LAYOUT:
    ws.append(list(row))
ws.sheet_state = "hidden"

define("OUT_RiskHigh", f"Axis!$B${SRS}")
define("OUT_RiskMid", f"Axis!$B${SRS + 1}")
define("OUT_RiskLow", f"Axis!$B${SRS + 2}")
define("OUT_RiskConflict", f"Axis!$B${SRS + 3}")
define("OUT_BasketN", f"Basket!$B${BE_}")
define("OUT_BasketShareMed", f"Basket!$B${BE_ + 1}")
define("OUT_BasketShareMedSame", f"Basket!$B${BE_ + 2}")
define("OUT_BasketShareMedYago", f"Basket!$B${BE_ + 3}")
define("OUT_BasketCond7", f"Basket!$B${BC + 2}")
define("OUT_BasketLastQ", f"Basket!$A${BQ[1]}")
define("OUT_BasketLastQN", f"Basket!$B${BQ[1]}")
define("OUT_BasketLastQMism", f"Basket!$E${BQ[1]}")

order = ["README", "Ladder", "Defs", "In", "Bridge", "Vendors", "Closure", "Velocity", "Basket", "Subst", "TokCal", "Axis", "TS", "Gaps", "Decisions", "Checks", "_layout"]
wb._sheets = [wb[n] for n in order]
OUT.parent.mkdir(exist_ok=True)
for old in OUT.parent.glob("*.xlsx"):
    old.unlink()
wb.save(OUT)

# ---------------------------------------------------------------- LibreOffice 重算並存回
soffice = shutil.which("soffice") or shutil.which("libreoffice")
if not soffice:
    sys.exit("找不到 soffice：無法重算。請安裝 LibreOffice 後重跑。")
tmp = tempfile.mkdtemp()
subprocess.run([soffice, "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", tmp, str(OUT)],
               check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=180,
               env={**os.environ, "HOME": tmp})
shutil.move(os.path.join(tmp, OUT.name), OUT)
shutil.rmtree(tmp, ignore_errors=True)
print("已建置並重算：", OUT.relative_to(HERE.parent.parent))
rc = subprocess.run([sys.executable, str(HERE / "check_adoptonomics.py"), str(OUT)]).returncode
sys.exit(rc)
