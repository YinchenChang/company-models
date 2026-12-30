#!/usr/bin/env python3
"""Robonomics（實體 AI 三層對帳）產生器。

讀 physical_ai/ 各線與個股模型的現行成品（data_only 快取值），寫成一本以 Excel 公式計算的活頁簿，
以 LibreOffice 重算後存檔。藍字＝從模型讀出的原值；黑字＝本檔公式。本檔只量測，不改任何模型。

用法（repo 根目錄）：python3 physical_ai/robonomics/build_robonomics.py
產出：physical_ai/robonomics/dist/<DATE>_Robonomics_<VERSION>.xlsx（dist/ 只留現行版一份）
"""
import glob
import os
import re
import shutil
import subprocess
import sys
import tempfile

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as L

VERSION = "v0.2.5"
DATE = "20261226"
HERE = os.path.dirname(os.path.abspath(__file__))
PA = os.path.dirname(HERE)  # physical_ai/
OUT = os.path.join(HERE, "dist", f"{DATE}_Robonomics_{VERSION}.xlsx")
YEARS = list(range(2027, 2033))
SCN = [("A", "高", 2), ("B", "基準", 1), ("C", "低", 0)]  # 個股情境、線情境、線欄位序

A_ = Font(name="Arial", size=10)
B_ = Font(name="Arial", size=10, bold=True)
BL = Font(name="Arial", size=10, color="0000FF")
T_ = Font(name="Arial", size=13, bold=True)
HF = PatternFill("solid", fgColor="D9E1F2")


def last(d):
    fs = sorted(glob.glob(os.path.join(PA, d, "dist", "*.xlsx")))
    if not fs:
        raise FileNotFoundError(d)
    return fs[-1]


def wbv(d):
    return openpyxl.load_workbook(last(d), data_only=True)


def base(d):
    return os.path.basename(last(d))


# ------------------------------------------------------------------ 讀線
def ds_table(d):
    out = {}
    for r in wbv(d)["下游取數"].iter_rows(values_only=True):
        if isinstance(r[0], str) and len(r) >= 5 and isinstance(r[3], (int, float)):
            out[r[0]] = (r[2], r[3], r[4])
    return out


H2B = ds_table("lines/humanoid")
H2B_FILE = base("lines/humanoid")
if "Q_PRS_SCN" not in H2B:
    sys.exit("停止：線 2b 成品不是 v0.4 以後的版本（缺 Q_PRS_SCN）")

# 線 6：行星滾柱絲杠需求（萬根），情境頁
L6_FILE = base("lines/components")
_l6 = wbv("lines/components")
_l6_2030 = None
for r in _l6["下游取數"].iter_rows(values_only=True):
    if isinstance(r[0], str) and r[0].startswith("行星滾柱絲杠需求量 2030"):
        _l6_2030 = (r[1], r[2], r[3])
if _l6_2030 is None:
    sys.exit("停止：線 6 下游取數找不到「行星滾柱絲杠需求量 2030」")
L6_SCREW = {}  # 線情境名 -> {年: 支}
for r in _l6["情境"].iter_rows(values_only=True):
    if r[0] == "PRS" and r[2] in ("低", "基準", "高") and isinstance(r[7], (int, float)):
        i = ("低", "基準", "高").index(r[2])
        if abs(r[7] - _l6_2030[i]) < 1e-6:  # 2026..2032 在第 4–10 欄；2030＝第 8 欄
            L6_SCREW[r[2]] = {2026 + k: r[3 + k] * 1e4 for k in range(7)}
if len(L6_SCREW) != 3:
    sys.exit("停止：線 6 情境頁找不到三個情境的行星滾柱絲杠需求量列")
# 線 6 需求量（情境頁 B 表，萬）與 Robotaxi 全球新增車輛（下游取數）
L6_UNITS = {}
_blk = None
for r in _l6["情境"].iter_rows(values_only=True):
    if isinstance(r[0], str) and r[0][:2] in ("A.", "B.", "C."):
        _blk = r[0][0]
    if _blk == "B" and r[0] in ("HR", "RV") and r[2] in ("低", "基準", "高") and isinstance(r[3], (int, float)):
        L6_UNITS[(r[0], r[2])] = {2026 + k: r[3 + k] * 1e4 for k in range(7)}
if len(L6_UNITS) != 6:
    sys.exit("停止：線 6 成品不是 v0.2 以後的版本，或情境頁找不到諧波、RV 需求量")
L6_RT = None
for r in _l6["下游取數"].iter_rows(values_only=True):
    if r[0] == "Robotaxi 年新增車輛 2030（全球）":
        L6_RT = (r[1] * 1e4, r[2] * 1e4, r[3] * 1e4)
if L6_RT is None:
    sys.exit("停止：線 6 成品不是 v0.2 以後的版本（缺 Robotaxi 年新增車輛 2030（全球））")
# 線 2a：工業 RV、諧波需求（顆）
L2A_FILE = base("lines/industrial_robot")
_ids = {r[0]: r[4] for r in wbv("lines/industrial_robot")["下游取數"].iter_rows(values_only=True) if isinstance(r[0], str) and r[0].startswith("IR.")}
_sfx = {"低": "lo", "基準": "base", "高": "hi"}
L2A = {(k, ln): {y: float(_ids[f"IR.red.{c}.units.{y}.{_sfx[ln]}"]) for y in range(2027, 2033)} for k, c in (("HR", "hd"), ("RV", "rv")) for ln in _sfx}
# 線 1a：美國年新增車輛 2030（台）
L1A_FILE = base("lines/robotaxi")
L1A_RT = None
for r in wbv("lines/robotaxi")["下游取數"].iter_rows(values_only=True):
    if r[0] == "RT_VEH_ADDS_2030":
        L1A_RT = (float(r[2]), float(r[3]), float(r[4]))
if L1A_RT is None:
    sys.exit("停止：線 1a 下游取數找不到 RT_VEH_ADDS_2030")


# ------------------------------------------------------------------ 讀整機廠
def path(d, sheet, label):
    ws = wbv(d)[sheet]
    hdr, rows = None, []
    for r in ws.iter_rows(values_only=True):
        if r[0] == "項目":
            hdr = [str(h)[:6] for h in r]
        if isinstance(r[0], str) and r[0].startswith(label):
            rows.append(r)
    if hdr is None or len(rows) < 3:
        raise KeyError((d, sheet, label))
    return [[float(r[hdr.index(f"FY{y}")]) for y in YEARS] for r in rows[:3]]  # A、B、C


TES_SH = path("tesla", "Optimus", "Tesla 占全球人形出貨")  # A、B、C；Tesla v0.4 起
MAKERS = [
    ("Tesla（Optimus 對外交付）", "tesla", path("tesla", "Optimus", "對外交付量"), "Optimus 頁「對外交付量」；＝線 2b 出貨 × 個股份額（Tesla v0.4 起；份額初值重現前版自設路徑）"),
    ("宇樹 Unitree", "unitree", path("unitree", "PL", "人形機器人出貨（台）"), "PL 頁；＝線出貨 × 自設份額"),
    ("優必選 UBTech（全尺寸）", "ubtech", path("ubtech", "PL", "全尺寸人形：銷量"), "PL 頁；＝線出貨 × 自設占比"),
    ("小鵬 IRON", "xpeng", path("xpeng", "PL", "人形機器人 IRON 出貨"), "PL 頁；＝線出貨 × 自設份額 × 爬坡"),
    ("Rainbow Robotics（輪式雙臂）", "rainbow_robotics", path("rainbow_robotics", "PL", "移動型人形：銷量"), "PL 頁；＝線出貨 × 自設占比"),
]


# ------------------------------------------------------------------ 讀份額
def inval(d, key):
    for r in wbv(d)["In"].iter_rows(values_only=True):
        if r[0] == key:
            return float(r[4]), str(r[1])
    raise KeyError((d, key))


# （零組件, 分母口徑, 資料夾, In 頁鍵, 公司）。分母口徑不同者不相加。
SH = [
    ("行星滾柱絲杠", "線 2b 需求量（支數；個股仍讀 v0.1）", "wuzhou", "sh30_B", "五洲新春"),
    ("行星滾柱絲杠", "線 2b 需求量（支數；個股仍讀 v0.1）", "beite", "sh30_B", "北特科技"),
    ("行星滾柱絲杠", "線 2b 需求量（支數；個股仍讀 v0.1）", "bester", "sh30_B", "貝斯特"),
    ("行星滾柱絲杠", "線 2b 需求量（支數；個股仍讀 v0.1）", "hengli", "hs30_B", "恆立"),
    ("行星滾柱絲杠", "線 6 市場金額", "schaeffler", "shr_B", "Schaeffler"),
    ("行星滾柱絲杠", "線 6 市場金額", "thk", "shr_B", "THK"),
    ("行星滾柱絲杠", "線 6 市場金額", "nsk", "shr_B", "NSK"),
    ("諧波減速機", "自設人形出貨 × 自設每台用量", "harmonic_drive", "shr_hum_B", "哈默納科"),
    ("諧波減速機", "線 2b 出貨 × 線 6 每台用量", "leaderdrive", "hs30_B", "綠的諧波"),
    ("諧波減速機", "全諧波市場（含工業）", "hota", "rshr_B", "和大"),
    ("致動器", "價值", "sanhua", "hs30_B", "三花"),
    ("致動器", "價值", "tuopu", "hs30_B", "拓普"),
    ("致動器", "供應的整機占全球出貨（台數）", "hyundai_mobis", "shr_B", "現代摩比斯"),
    ("六維力感測", "線 6 市場金額", "novanta", "shr_B", "Novanta（ATI）"),
    ("六維力感測", "線 6 需求量（顆數）", "keli", "fshare_B", "柯力傳感"),
    ("無框力矩馬達", "模型內說明（未追到計算式）", "nidec", "shr_B", "Nidec"),
    ("無框力矩馬達", "模型內說明（未追到計算式）", "regal_rexnord", "shr_B", "Regal Rexnord（Kollmorgen）"),
    ("無框力矩馬達", "模型內說明（未追到計算式）", "teco", "rshr_B", "東元"),
    ("電池", "模型內說明（未追到計算式）", "lges", "shr_B", "LGES"),
    ("電池", "模型內說明（未追到計算式）", "samsung_sdi", "shr_B", "Samsung SDI"),
    ("相機模組（機器人與 Robotaxi）", "模型內說明（未追到計算式）", "lg_innotek", "shr_B", "LG Innotek"),
    ("相機模組（機器人與 Robotaxi）", "模型內說明（未追到計算式）", "sunny", "shr_B", "舜宇"),
    ("相機鏡頭（機器人與 Robotaxi）", "模型內說明（未追到計算式）", "gseo", "rshr_B", "玉晶光"),
    ("相機鏡頭（機器人與 Robotaxi）", "模型內說明（未追到計算式）", "largan", "pshr_B", "大立光"),
    ("人形 3D 相機", "用量", "orbbec", "hs30_B", "奧比中光"),
    ("觸覺感測", "線 6 市場金額", "hanwei", "fshare_B", "漢威科技"),
    ("空心杯馬達", "用量", "moons", "hs30_B", "鳴志"),
    ("伺服驅動", "模型內說明（未追到計算式）", "inovance", "hs30_B", "匯川"),
    ("靈巧手", "需求", "zhaowei", "hs30_B", "兆威"),
    ("線束", "模型內說明（未追到計算式）", "bizlink", "hshr_B", "貿聯"),
]
SHARES = [(g, den, n, base(d), k) + inval(d, k) for g, den, d, k, n in SH]

# Robotaxi：美國趟數份額（線 1a 市場狀態，兩個未上市分部模型各自讀入）
RT_Y = list(range(2026, 2033))
RT = {"Waymo": [inval("waymo", f"lws_{y}_B")[0] for y in RT_Y],
      "Tesla Robotaxi": [inval("tesla_robotaxi", f"lts_{y}_B")[0] for y in RT_Y]}

# 誰讀哪條線：建置程式是否引用該線的成品檔
LINES = [("1a", "robotaxi"), ("1b", "smart_car"), ("2a", "industrial_robot"), ("2b", "humanoid"), ("3", "warehouse"), ("6", "components")]
LINE_KEY = {}
for code, d in LINES:
    core = re.sub(r"^\d+_", "", os.path.basename(last(f"lines/{d}")))
    core = re.sub(r"_v[\d.]+\.xlsx$", "", core)
    LINE_KEY[code] = (f"lines/{d}", core)
READS = []
for d in sorted(os.listdir(PA)):
    bs = glob.glob(os.path.join(PA, d, "build_*.py"))
    if bs:
        bs = glob.glob(os.path.join(PA, d, "*.py"))  # 含被建置程式載入的資料檔
    if not bs or d in ("lines", "map", "robonomics"):
        continue
    src = "".join(open(b, encoding="utf-8").read() for b in bs)
    src_nospace = src.replace('", "', "/").replace("', '", "/")
    READS.append((d, [("引用" if (LINE_KEY[c][0] in src_nospace or LINE_KEY[c][1] in src) else "") for c, _ in LINES]))

# 線 2b 單價（基準規格頁用）
_h_in = wbv("lines/humanoid")["輸入"]
P_HARM = P_SCREW_CASES = None
CASES = []
for r in _h_in.iter_rows(values_only=True):
    if r[0] == "p_harm":
        P_HARM = (float(r[4]), float(r[5]), float(r[6]))
    if r[0] in (1, 2, 3, 4, 5) and isinstance(r[1], str) and r[3] in ("CNY", "USD") and isinstance(r[5], (int, float)):
        CASES.append((int(r[0]), r[1], float(r[5])))  # 第 6 欄＝美元單價
if P_HARM is None or len(CASES) != 5:
    sys.exit("停止：線 2b 輸入頁找不到諧波單價或絲杠單價情形")

# ================================================================== 寫活頁簿
wb = openpyxl.Workbook()
LAY = []  # (sheet, kind, r1, r2, ncols, text)


class Sh:
    def __init__(self, title, first=False):
        self.ws = wb.active if first else wb.create_sheet(title)
        self.ws.title = title
        self.r = 1
        self.n = title

    def put(self, r, c, v, font=A_, fmt=None, fill=None):
        cell = self.ws.cell(r, c, v)
        cell.font = font
        if fmt:
            cell.number_format = fmt
        if fill:
            cell.fill = fill
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        return cell

    def title(self, t):
        self.put(self.r, 1, t, T_)
        LAY.append((self.n, "title", self.r, self.r, 1, t))
        self.r += 2

    def h(self, t):
        self.put(self.r, 1, t, B_)
        LAY.append((self.n, "h", self.r, self.r, 1, t))
        self.r += 1

    def note(self, t):
        self.put(self.r, 1, t)
        LAY.append((self.n, "note", self.r, self.r, 1, t))
        self.r += 1

    def head(self, vals):
        for i, v in enumerate(vals, 1):
            self.put(self.r, i, v, B_, fill=HF)
        self._t0, self._nc = self.r, len(vals)
        self.r += 1

    def row(self, cells):
        """cells：純值，或 (值, 'in'|'f'|'b', 數字格式)。回傳列號。"""
        for i, c in enumerate(cells, 1):
            if isinstance(c, tuple):
                v, kind, fmt = c
                self.put(self.r, i, v, {"in": BL, "f": A_, "b": B_}[kind], fmt)
            else:
                self.put(self.r, i, c)
        self.r += 1
        return self.r - 1

    def end(self, t=""):
        LAY.append((self.n, "table", self._t0, self.r - 1, self._nc, t))
        self.r += 1

    def widths(self, w):
        for i, x in enumerate(w, 1):
            self.ws.column_dimensions[L(i)].width = x


def ycols(c0):
    return [L(c0 + j) for j in range(len(YEARS))]


CHK = []  # (名稱, 公式字串, 說明)

# ---------------------------------------------------------------- 說明
s = Sh("說明", first=True)
s.title(f"Robonomics｜實體 AI 三層對帳 {VERSION}")
for t in [
    "命題：AI 走進實體世界（Robotaxi、FSD 與同類功能、人形機器人）時，終端的部署量、每台用量與零組件廠的營收，三層之間必須對得起來。"
    "本檔把各線模型與各個股模型的假設放在一起，檢查它們能不能同時成立。",
    "位置：AI實體應用 專案的對帳層，對應 AI供應鏈 的 Tokenomics ↔ Wattonomics ↔ Siliconomics ↔ 個股模型。只量測、不改任何模型；發現的不一致回到各線與各個股模型去改。",
    "怎麼讀：藍字＝從模型讀出的原值；黑字＝本檔公式。情境對應：個股情境 A／B／C 對線的 高／基準／低。",
    "標記：線的全球人形出貨、採用比例、各家份額都是 [Assumed]；每台全尺寸用量是 [Interested-party]（賣方拆解）。本檔所有比值都是 [Derived]，只和這些輸入一樣可靠；"
    "「未超過」只表示假設之間不矛盾，不表示假設正確。",
    "基準規格：絲杠的「支」與諧波的「顆」目前都沒有換成基準規格當量，本版所有支數與顆數一律是「未校準」（見「基準規格」頁）。",
    "範圍：三個終端（Robotaxi、FSD 與同類功能、人形機器人）與中上游硬體零組件。工業機器人只納入零組件層的工業需求（供應商營收與產能的分母），整機層暫緩；機器人智能暫緩。暫緩不是排除。",
    "本版完成量測：人形（各家加總、單一整機廠用量、零組件份額）、Robotaxi 美國營運商份額、零組件層的分母（減速機的工業＋人形需求、Robotaxi 新增車輛的美國與美國以外）。只盤點未量測：Robotaxi 中國與海外、FSD 與同類功能、對供應商營收實績的檢驗。",
    "限制：(1) 只涵蓋已建模型的公司，Figure、智元、Agility、Boston Dynamics 等沒有模型，「各家加總」是下限；(2) Tesla 是對外交付量，不含自用；線是全球出貨（含小型機）；"
    "(3) 「單一整機廠用量」假設 Optimus 量產版每台 14 支行星滾柱絲杠（低情境 10 支）、16 個旋轉關節全用諧波（線 2b 的全尺寸規格；14 個列敏感度），Tesla 模型本身沒有每台用量；"
    "(4) 下游個股模型目前仍讀線 2b v0.1，本檔讀的是線 2b 現行版（v0.5，出貨與零件列同 v0.4），個股改讀後數字會變；(5) 達明的模型也有人形台數（2030 年基準約 250 台），量太小未列入各家加總。",
]:
    s.note(t)
s.widths([160])

# ---------------------------------------------------------------- 層級與恆等式
s = Sh("層級與恆等式")
s.title("層級與恆等式")
s.note("每個終端各有四層；恆等式是「必須同時成立的等式或不等式」，不是準確度排名。差距先分成覆蓋、時差、殘差三種；基準看證據，不看數字高低。")
s.head(["終端", "層", "對應 AI供應鏈", "內容（repo 現況）", "恆等式", "最可靠的證據在哪", "本版狀態"])
for r in [
    ("人形機器人", "0 單位經濟", "Tokenomics", "線 2b：每台 BOM、售價、回本期", "回本期 → 合理部署速度", "無（使用端實測生產力未取得）", "未量測"),
    ("人形機器人", "1 部署量", "Wattonomics", "線 2b 全球出貨；各整機廠模型的出貨", "Σ 各家出貨 ≤ 全球出貨", "整機廠已公布銷量；全球量只有研調與指引", "已量測（人形_各家加總）"),
    ("人形機器人", "2 零部件", "Siliconomics", "線 2b 每台用量與採用比例；線 6；零組件個股份額", "出貨 × 每台用量 × 份額 ≈ 供應商營收；Σ 份額 ≤ 100%；單一整機廠用量 ≤ 全球需求", "供應商營收實績（營收幾乎全是工業用途，須先扣工業需求）", "已量測（人形_單一廠用量、人形_零組件份額、零組件_分母）；對供應商營收未量測"),
    ("人形機器人", "個股", "個股模型", "終端廠與零組件廠模型", "個股讀線、不自設", "—", "已盤點（誰讀線）"),
    ("Robotaxi", "0 單位經濟", "Tokenomics", "線 1a：每英里成本堆疊", "價格 − 全成本 → 擴張速度", "監理季報、公司揭露", "未量測"),
    ("Robotaxi", "1 部署量", "Wattonomics", "線 1a 美國趟數、營運商份額、車隊", "Σ 營運商份額 ≤ 100%；趟數 ÷ 每車每日趟數 ＝ 車隊", "監理資料（美國）", "美國份額已量測（Robotaxi_美國份額）；中國與海外沒有市場層"),
    ("Robotaxi", "2 零部件", "Siliconomics", "線 6 的 LiDAR、相機；線 1a 年新增車輛", "新增車輛 × 每車用量 × 份額 ≈ 供應商出貨", "LiDAR 廠出貨實績", "線 6 v0.2 的美國新增車輛已改讀線 1a；美國以外是假設值（零組件_分母）；對 LiDAR 廠出貨未量測"),
    ("FSD 與同類功能", "0 單位經濟", "Tokenomics", "線 1b：每車智能內容、訂閱月費與毛利", "—", "公司揭露的活躍數、月費", "未量測"),
    ("FSD 與同類功能", "1 部署量", "Wattonomics", "線 1b：FSD 活躍數、中國城市 NOA 新車數", "Σ 各車廠城市 NOA 新車 ≤ 線；整機廠模型活躍數 ＝ 線", "公司揭露；月交付統計", "未量測；Tesla 模型的 FSD 路徑沒有讀線 1b"),
    ("FSD 與同類功能", "2 零部件", "Siliconomics", "線 1b 每車內容、線控底盤；線 6", "新車 × 每車內容 × 份額 ≈ 供應商營收；Σ 方案商份額 ≤ 100%", "供應商營收", "未量測；海外非 Tesla 同類功能列為覆蓋缺口"),
    ("工業機器人（只取零組件層）", "2 零部件", "Siliconomics", "線 2a：RV、諧波需求與市場（有 IFR、JARA 實績）", "（工業需求＋人形需求）× 份額 ≈ 供應商營收；合計需求 ≤ 產能", "IFR、JARA、供應商營收", "分母已量測（零組件_分母）；對供應商營收與產能未量測"),
]:
    s.row(list(r))
s.end()
s.widths([18, 12, 14, 38, 44, 34, 40])

# ---------------------------------------------------------------- 基準規格
s = Sh("基準規格")
s.title("基準規格：絲杠與諧波的衡量單位")
s.note("為什麼需要：Tokenomics 的 token 先定義基準工作負載與基準層級，再把其他層級換成當量才相加。絲杠的「支」、諧波的「顆」也一樣：同樣叫一支，"
       "大小、負載、精度與價格可以差一個數量級。沒有基準規格時，跨公司加總支數、拿支數乘單一價格，都是把不同東西相加。")
s.note("規則（固定規格）：凡跨公司或跨線加總支數、顆數，或以支數 × 單價推市場，先換成基準規格當量；沒有換算的數字一律標「未校準」。當量係數以價格比為主基礎，並列額定推力（或扭矩）比作另一種基礎。")
s.h("A. 現況：同一個零組件的單價出處差多少（線 2b 輸入頁）")
s.head(["零組件", "出處或情形", "美元單價", "標記"])
r0 = s.r
s.row(["諧波減速機", "線 2b 低", (P_HARM[0], "in", "#,##0"), "[Derived]"])
s.row(["諧波減速機", "線 2b 基準", (P_HARM[1], "in", "#,##0"), "[Derived]"])
r_hh = s.row(["諧波減速機", "線 2b 高", (P_HARM[2], "in", "#,##0"), "[Derived]"])
r_h_ratio = s.row(["諧波減速機", "高 ÷ 低（倍）", (f"=C{r_hh}/C{r0}", "f", "0.0"), "[Derived]"])
rs0 = s.r
for no, lab, usd in CASES:
    s.row(["行星滾柱絲杠", f"情形 {no}：{lab}", (usd, "in", "#,##0"), "[Interested-party]" if no >= 4 else "[Derived] 原幣為 Interested-party，以假設匯率換算"])
rs1 = s.r - 1
r_s_ratio = s.row(["行星滾柱絲杠", "最高 ÷ 最低（倍）", (f"=MAX(C{rs0}:C{rs1})/MIN(C{rs0}:C{rs1})", "f", "0.0"), "[Derived]"])
s.end()
s.h("B. 規格分級的錨：Optimus 的致動器（Tesla AI Day 2022；公司簡報，經二手轉述）")
s.head(["類別", "級別", "額定值", "單位", "主要用在", "每台數量", "標記"])
for cat, lv, val, unit, where, n, tag in [
    ("旋轉致動器（用諧波等減速機）", "小", 20, "N·m", "腕部（推定）", "2（推定）", "[Assumed] 級別對部位未見出處；依部位數量與負載推定"),
    ("旋轉致動器（用諧波等減速機）", "中", 110, "N·m", "肩部為主（推定）", "未取得", "[Assumed] 級別對部位未見出處；肩 6、軀幹 2、髖 4 由中、大兩級分擔"),
    ("旋轉致動器（用諧波等減速機）", "大", 180, "N·m", "軀幹、髖部（推定）", "未取得", "[Assumed] 同上"),
    ("線性致動器（用行星滾柱絲杠）", "小", 500, "N", "腕部（另有賣方報告指這 4 個用梯形絲杠，見下方說明）", (4, "in", "0"), "[Interested-party] 部位數量為賣方報告；級別對部位為專利摘要的二手整理"),
    ("線性致動器（用行星滾柱絲杠）", "中", 3900, "N", "肘部 2、踝部 4", (6, "in", "0"), "[Interested-party] 同上；第三方關節表標為估計值"),
    ("線性致動器（用行星滾柱絲杠）", "大", 8000, "N", "膝部 2、髖部 2", (4, "in", "0"), "[Interested-party] 同上"),
]:
    s.row([cat, lv, (val, "in", "#,##0"), unit, where, n, tag])
s.end()
s.note("B 表說明：2022 年原型機是 28 個致動器、六種設計（三種旋轉、三種線性），賣方報告的部位數量是旋轉 14 個（肩 6、腕 2、髖 4、軀幹 2）、線性 14 個（肘 2、腕 4、髖 2、膝 2、踝 4）。"
       "兩點與線 2b 不同：(1) 線 2b 用 16 個旋轉關節，這裡是 14 個；(2) 有賣方報告指腕部的 4 個線性致動器用梯形絲杠而非行星滾柱絲杠，若屬實，每台行星滾柱絲杠是 10 支而非 14 支。"
       "中級線性（3,900 N）是數量最多的一級。以上都是 2022 年原型機的二手資料，量產版配置未取得。"
       "專案負責人 2026-12-02 的決定（線 2b v0.4 已寫入）：每台行星滾柱絲杠基準維持 14 支，10 支列為低情境，等量產版拆解再定；旋轉關節基準維持 16 個，14 個列為敏感度；110 N·m 級的用途維持「肩部為主（推定）」，沒有第一手資料可更正。")
s.h("C. 基準規格（專案負責人 2026-12-02 確認採用；本版尚未套用）")
s.head(["零組件", "基準規格", "當量係數的算法", "缺的輸入", "本版狀態"])
s.row(["行星滾柱絲杠", "Optimus 類全尺寸人形線性致動器用的倒置行星滾柱絲杠，中級（額定推力 3,900 N 級）", "某規格的當量＝該規格單價 ÷ 基準規格單價；並列額定推力比", "各級的每台數量；各級單價（同一供應商、同一年）；小型機與車用絲杠的對應級別", "未校準"])
s.row(["諧波減速機", "Optimus 類全尺寸人形旋轉致動器用的諧波減速機，中級（額定扭矩 110 N·m 級）", "某規格的當量＝該規格單價 ÷ 基準規格單價；並列額定扭矩比", "各級的每台數量；哪些旋轉關節實際用諧波（其餘用行星等）；各級單價", "未校準"])
s.end()
s.widths([30, 60, 44, 50, 22, 16, 50])

# ---------------------------------------------------------------- 人形_各家加總
s = Sh("人形_各家加總")
s.title("人形：各整機廠模型的出貨加總 對 線 2b 全球出貨（台）")
s.note(f"恆等式：Σ 各家出貨 ≤ 全球出貨。來源：各模型現行成品；線＝{H2B_FILE} 下游取數頁 SHIP_<年>。台數未分全尺寸與小型機，屬未校準。")
SUM = {}
for si, (sc, lname, li) in enumerate(SCN):
    s.h(f"情境 {sc}（個股）對 線「{lname}」")
    s.head(["項目", "來源模型", "取數位置"] + [str(y) for y in YEARS])
    first = s.r
    for name, d, p, src in MAKERS:
        s.row([name, base(d), src] + [(p[si][j], "in", "#,##0") for j in range(6)])
    lastr = s.r - 1
    cs = ycols(4)
    sumr = s.row([("五家合計", "b", None), "", ""] + [(f"=SUM({c}{first}:{c}{lastr})", "b", "#,##0") for c in cs])
    liner = s.row([f"線 2b 全球人形出貨（{lname}）", H2B_FILE, "下游取數 SHIP_<年>"] + [(float(H2B[f"SHIP_{y}"][li]), "in", "#,##0") for y in YEARS])
    s.row([("五家合計 ÷ 全球", "b", None), "", ""] + [(f"={c}{sumr}/{c}{liner}", "b", "0.0%") for c in cs])
    s.row([("其中 Tesla ÷ 全球", "b", None), "", ""] + [(f"={c}{first}/{c}{liner}", "b", "0.0%") for c in cs])
    s.row(["留給未建模廠商的量（台）", "", ""] + [(f"={c}{liner}-{c}{sumr}", "f", "#,##0") for c in cs])
    judge = s.row(["是否超過全球", "", ""] + [(f'=IF({c}{sumr}>{c}{liner},"超過","未超過")', "f", None) for c in cs])
    s.end(f"情境 {sc}")
    SUM[sc] = (first, sumr, liner, judge)
    CHK.append((f"人形 各家加總 ≤ 全球（情境 {sc}）", f"=IF(COUNTIF('人形_各家加總'!D{judge}:I{judge},\"超過\")=0,\"OK\",\"FAIL\")", "2027–2032 各年"))
s.widths([32, 40, 44, 12, 12, 12, 12, 12, 12])

# ---------------------------------------------------------------- 人形_單一廠用量
s = Sh("人形_單一廠用量")
s.title("人形：Tesla 模型的 Optimus 台數隱含的用量 對 線的全球需求")
s.note("恆等式：單一整機廠的用量 ≤ 全球需求（同一情境）。Tesla 模型本身沒有每台用量；這裡用線 2b 的全尺寸規格 × Tesla 的台數，每台絲杠支數各情境與線 2b 用同一個值（低情境 10 支，基準與高 14 支）。支數與顆數都未校準（未換成基準規格當量）。")
s.head(["輸入", "值", "單位", "來源", "標記"])
R_Q = {}
for _lname, _li in (("低", 0), ("基準", 1), ("高", 2)):
    R_Q[_lname] = s.row([f"每台行星滾柱絲杠（線「{_lname}」）", (float(H2B["Q_PRS_SCN"][_li]), "in", "0"), "支/台", f"線 2b 下游取數 Q_PRS_SCN（{_lname}）",
                         "[Interested-party]；套到 Optimus 量產版是 [Assumed]" + ("；10 支＝腕部 4 個線性致動器用梯形絲杠的說法，未見第一手出處" if _li == 0 else "")])
r_q14s = s.row(["敏感度：旋轉關節 14 個", (float(H2B["Q_ROTARY"][0]), "in", "0"), "顆/台", "線 2b 下游取數 Q_ROTARY（低）", "[Interested-party] 2022 年原型機的二手資料；只作敏感度"])
r_q16 = s.row(["全尺寸每台旋轉關節（假設全用諧波）", (float(H2B["Q_ROTARY"][1]), "in", "0"), "顆/台", "線 2b 下游取數 Q_ROTARY（基準）", "[Interested-party]；「全用諧波」是 [Assumed]"])
s.end("每台用量")
USE = {}
for si, (sc, lname, li) in enumerate(SCN):
    s.h(f"情境 {sc}（個股）對 線「{lname}」")
    s.head(["項目", "來源"] + [str(y) for y in YEARS])
    cs = ycols(3)
    tes = MAKERS[0][2][si]
    r_t = s.row(["Tesla Optimus 對外交付（台）", base("tesla")] + [(tes[j], "in", "#,##0") for j in range(6)])
    r_ad = s.row(["線 2b 絲杠採用比例", "下游取數 SCREW_ADOPT_<年>"] + [(float(H2B[f"SCREW_ADOPT_{y}"][li]), "in", "0.0%") for y in YEARS])
    r_sd = s.row(["線 2b 全球絲杠需求（支）", "下游取數 SCREW_UNITS_<年>"] + [(float(H2B[f"SCREW_UNITS_{y}"][li]), "in", "#,##0") for y in YEARS])
    r_had = s.row(["線 2b 諧波採用比例", "下游取數 HARM_ADOPT_<年>"] + [(float(H2B[f"HARM_ADOPT_{y}"][li]), "in", "0.0%") for y in YEARS])
    r_hd = s.row(["線 2b 全球諧波需求（顆）", "下游取數 HARM_UNITS_<年>"] + [(float(H2B[f"HARM_UNITS_{y}"][li]), "in", "#,##0") for y in YEARS])
    r_l6 = s.row(["線 6 人形絲杠需求（支）", f"{L6_FILE} 情境頁"] + [(float(L6_SCREW[lname][y]), "in", "#,##0") for y in YEARS])
    r_tsh = s.row(["Tesla 占全球人形出貨（個股模型的輸入）", "Tesla Optimus 頁「Tesla 占全球人形出貨」"] + [(TES_SH[si][j], "in", "0.00%") for j in range(6)])
    r_lsh = s.row(["線 2b 龍頭占比", "下游取數 LEAD_SHARE_<年>"] + [(float(H2B[f"LEAD_SHARE_{y}"][li]), "in", "0.00%") for y in YEARS])
    r_jsh = s.row(["份額：個股是否高於線 2b 龍頭占比", "線的絲杠與諧波採用比例用線自己的龍頭占比"] + [(f'=IF({c}{r_tsh}>{c}{r_lsh}+0.0000001,"超過","未超過")', "f", None) for c in cs])
    r_ts = s.row(["Tesla 隱含絲杠用量（支）", "＝台數 × 每台支數"] + [(f"={c}{r_t}*$B${R_Q[lname]}", "f", "#,##0") for c in cs])
    r_r1 = s.row([("Tesla 絲杠 ÷ 線 2b 絲杠需求", "b", None), ""] + [(f"={c}{r_ts}/{c}{r_sd}", "b", "0.00") for c in cs])
    r_r6 = s.row(["Tesla 絲杠 ÷ 線 6 絲杠需求", ""] + [(f"={c}{r_ts}/{c}{r_l6}", "f", "0.00") for c in cs])
    r_26 = s.row([("線 6 絲杠需求 ÷ 線 2b 絲杠需求", "b", None), "線 6 v0.2 起直接讀線 2b，必然等於 1"] + [(f"={c}{r_l6}/{c}{r_sd}", "b", "0.00") for c in cs])
    r_th = s.row(["Tesla 隱含諧波用量（顆）", "＝台數 × 每台顆數"] + [(f"={c}{r_t}*$B${r_q16}", "f", "#,##0") for c in cs])
    r_rh = s.row([("Tesla 諧波 ÷ 線 2b 諧波需求", "b", None), ""] + [(f"={c}{r_th}/{c}{r_hd}", "b", "0.00") for c in cs])
    r_js = s.row(["絲杠：是否超過線 2b", ""] + [(f'=IF({c}{r_r1}>1,"超過","未超過")', "f", None) for c in cs])
    r_jh = s.row(["諧波：是否超過線 2b", ""] + [(f'=IF({c}{r_rh}>1,"超過","未超過")', "f", None) for c in cs])
    r_hd14 = s.row(["敏感度：旋轉關節 14 個時的線 2b 諧波需求（顆）", "下游取數 HARM_UNITS_ROT14_<年>"] + [(float(H2B[f"HARM_UNITS_ROT14_{y}"][li]), "in", "#,##0") for y in YEARS])
    s.row(["敏感度：上列 ÷ 線 2b 全球諧波需求", "＝14 ÷ 16；Tesla 與線若同時改成 14 個，Tesla ÷ 線的比值不變"] + [(f"={c}{r_hd14}/{c}{r_hd}", "f", "0.000") for c in cs])
    r_j6 = s.row(["線 6 與線 2b 的絲杠需求是否一致（±5%）", ""] + [(f'=IF(ABS({c}{r_26}-1)<=0.05,"一致","不一致")', "f", None) for c in cs])
    s.end(f"情境 {sc}")
    USE[sc] = dict(r1=r_r1, rh=r_rh, r26=r_26, js=r_js, jh=r_jh, ad=r_ad, sd=r_sd)
    CHK.append((f"人形 Tesla 絲杠用量 ≤ 線 2b 需求（情境 {sc}）", f"=IF(COUNTIF('人形_單一廠用量'!C{r_js}:H{r_js},\"超過\")=0,\"OK\",\"FAIL\")", "線 2b v0.2 已處理；龍頭占比初值取自 Tesla 路徑，兩邊又用同一個每台支數，本項在對應情境必然成立，不是獨立驗證"))
    CHK.append((f"人形 Tesla 諧波用量 ≤ 線 2b 需求（情境 {sc}）", f"=IF(COUNTIF('人形_單一廠用量'!C{r_jh}:H{r_jh},\"超過\")=0,\"OK\",\"FAIL\")", "線 2b v0.3 已處理；龍頭占比初值取自 Tesla 路徑，本項在對應情境必然成立，不是獨立驗證"))
    CHK.append((f"人形 Tesla 份額（個股）≤ 線 2b 龍頭占比（情境 {sc}）", f"=IF(COUNTIF('人形_單一廠用量'!C{r_jsh}:H{r_jsh},\"超過\")=0,\"OK\",\"FAIL\")", "Tesla v0.4 起份額是個股模型的輸入；線 2b 的龍頭占比是線內寫死的輸入，初值由同一條 Tesla 路徑進位得出，現在必然成立；任一邊改值後才有檢查力。本頁只查 2027–2032 年，Tesla 模型對帳頁查到 2035 年"))
    CHK.append((f"線 6 與線 2b 的絲杠需求一致（情境 {sc}）", f"=IF(COUNTIF('人形_單一廠用量'!C{r_j6}:H{r_j6},\"不一致\")=0,\"OK\",\"FAIL\")", "2027–2032 各年；線 6 v0.2 已改讀線 2b，改讀後必然成立，檢查的是有沒有讀錯"))
s.widths([36, 34, 13, 13, 13, 13, 13, 13])

# ---------------------------------------------------------------- FSD_讀線
s = Sh("FSD_讀線")
s.title("FSD：Tesla 模型的 FSD 營收 對 線 1b")
s.note("恆等式：整機廠模型＝線（Tesla 是線 1b 的 FSD 唯一對象）。Tesla v0.5 起 FY2027 以後的 FSD 營收讀線 1b v0.2 的基準路徑；線 1b 的基準路徑目前選「Tesla 模型路徑」（原檔假設），線自估（式 B）並列。所以「Tesla＝線基準路徑」必然成立，有資訊的是基準路徑與線自估的差。會計年度、百萬美元。")
_l1 = {(r[0].split(" ")[0], int(r[1])): r[3] for r in wbv("lines/smart_car")["下游取數"].iter_rows(values_only=True)
       if isinstance(r[0], str) and r[0].startswith("FSD_") and isinstance(r[1], (int, float)) and isinstance(r[3], (int, float))}
_tf = path("tesla", "PL", "  FSD")[1]  # 情境 B（三情境相同）
s.head(["項目", "來源"] + [str(y) for y in YEARS])
cs = ycols(3)
r_tf = s.row(["Tesla 模型 FSD 營收（情境 B）", base("tesla") + " PL 頁"] + [(_tf[j], "in", "#,##0") for j in range(6)])
r_lb = s.row(["線 1b 基準路徑", base("lines/smart_car") + " 下游取數 FSD_REV_FY"] + [(float(_l1[("FSD_REV_FY", y)]), "in", "#,##0") for y in YEARS])
r_lo = s.row(["線 1b 自估（基準情境）", "下游取數 FSD_OWN_REV_FY"] + [(float(_l1[("FSD_OWN_REV_FY", y)]), "in", "#,##0") for y in YEARS])
r_d1 = s.row([("Tesla ÷ 線 1b 基準路徑 − 1", "b", None), "應為 0"] + [(f"={c}{r_tf}/{c}{r_lb}-1", "b", "0.0%") for c in cs])
r_d2 = s.row([("線 1b 基準路徑 ÷ 線自估 − 1", "b", None), "正＝基準路徑（原檔假設）較高"] + [(f"={c}{r_lb}/{c}{r_lo}-1", "b", "0.0%") for c in cs])
s.end("FSD 營收")
CHK.append(("FSD Tesla 模型營收＝線 1b 基準路徑（2027–2032）", f"=IF(SUMPRODUCT(--(ABS('FSD_讀線'!C{r_d1}:H{r_d1})>0.000001))=0,\"OK\",\"FAIL\")", "Tesla v0.5 讀線 1b v0.2；線 1b 的基準路徑選的是 Tesla 模型自己的原檔路徑，本項必然成立，檢查的是有沒有讀錯；只查到 2032 年，Tesla 模型對帳頁查到 2035 年。線自估與基準路徑的差見 FSD_讀線頁"))
s.widths([34, 44, 13, 13, 13, 13, 13, 13])

# ---------------------------------------------------------------- 零組件_分母
s = Sh("零組件_分母")
s.title("零組件層的分母：工業需求＋人形需求（減速機），與 Robotaxi 新增車輛")
s.note("恆等式：線 6 的需求量＝應用線的需求量加總（線 6 只讀、不自設）。減速機的分母是工業（線 2a，含替換係數）加人形（線 2b）；供應商的營收與產能要對這個合計，不是只對人形。"
       "顆數未校準：工業用與人形用的諧波規格不同，還沒換成基準規格當量，合計只表示數量級。")
DEN = {}
for si, (sc, lname, li) in enumerate(SCN):
    s.h(f"線「{lname}」（對個股情境 {sc}）")
    s.head(["項目", "來源"] + [str(y) for y in YEARS])
    cs = ycols(3)
    r_hi = s.row(["諧波：工業含協作（顆）", f"{L2A_FILE} IR.red.hd.units"] + [(L2A[("HR", lname)][y], "in", "#,##0") for y in YEARS])
    r_hh = s.row(["諧波：人形（顆）", f"{H2B_FILE} HARM_UNITS_<年>"] + [(float(H2B[f"HARM_UNITS_{y}"][li]), "in", "#,##0") for y in YEARS])
    r_hs = s.row([("諧波：工業＋人形", "b", None), ""] + [(f"={c}{r_hi}+{c}{r_hh}", "b", "#,##0") for c in cs])
    r_h6 = s.row(["諧波：線 6 需求量（顆）", f"{L6_FILE} 情境頁 B 表"] + [(float(L6_UNITS[("HR", lname)][y]), "in", "#,##0") for y in YEARS])
    r_hj = s.row(["諧波：線 6 是否等於應用線加總（±0.1%）", ""] + [(f'=IF(ABS({c}{r_h6}/{c}{r_hs}-1)<=0.001,"一致","不一致")', "f", None) for c in cs])
    r_hp = s.row([("諧波：人形占合計", "b", None), "供應商營收的分母中人形的比重"] + [(f"={c}{r_hh}/{c}{r_hs}", "b", "0.0%") for c in cs])
    r_ri = s.row(["RV：工業（顆；人形不用 RV）", f"{L2A_FILE} IR.red.rv.units"] + [(L2A[("RV", lname)][y], "in", "#,##0") for y in YEARS])
    r_r6 = s.row(["RV：線 6 需求量（顆）", f"{L6_FILE} 情境頁 B 表"] + [(float(L6_UNITS[("RV", lname)][y]), "in", "#,##0") for y in YEARS])
    r_rj = s.row(["RV：線 6 是否等於線 2a（±0.1%）", ""] + [(f'=IF(ABS({c}{r_r6}/{c}{r_ri}-1)<=0.001,"一致","不一致")', "f", None) for c in cs])
    s.end(f"線 {lname}")
    DEN[sc] = dict(hp=r_hp)
    CHK.append((f"線 6 諧波需求＝線 2a 工業＋線 2b 人形（情境 {sc}）", f"=IF(COUNTIF('零組件_分母'!C{r_hj}:H{r_hj},\"不一致\")=0,\"OK\",\"FAIL\")", "2027–2032 各年；線 6 v0.2 改讀後必然成立，檢查的是有沒有讀錯"))
    CHK.append((f"線 6 RV 需求＝線 2a（情境 {sc}）", f"=IF(COUNTIF('零組件_分母'!C{r_rj}:H{r_rj},\"不一致\")=0,\"OK\",\"FAIL\")", "同上"))
s.h("Robotaxi 年新增車輛 2030（台）：線 6 全球 對 線 1a 美國")
s.head(["項目", "來源", "低", "基準", "高"])
r_rtg = s.row(["線 6 全球年新增車輛", f"{L6_FILE} 下游取數"] + [(v, "in", "#,##0") for v in L6_RT])
r_rtu = s.row(["線 1a 美國年新增車輛", f"{L1A_FILE} RT_VEH_ADDS_2030"] + [(v, "in", "#,##0") for v in L1A_RT])
r_rtx = s.row([("美國以外（線 6 自設，[Assumed]；線 1a 沒有市場層）", "b", None), "＝全球 − 美國"] + [(f"={c}{r_rtg}-{c}{r_rtu}", "b", "#,##0") for c in "CDE"])
s.row(["美國以外占全球", ""] + [(f"={c}{r_rtx}/{c}{r_rtg}", "f", "0.0%") for c in "CDE"])
r_rtj = s.row(["全球是否不小於美國", ""] + [(f'=IF({c}{r_rtg}>={c}{r_rtu},"未超過","超過")', "f", None) for c in "CDE"])
s.end("Robotaxi")
s.note("美國以外的量是覆蓋缺口的暫用值：初值讓全球合計重現線 6 v0.1 的自設值，沒有獨立證據；線 1a 補上中國市場層後改讀。")
CHK.append(("Robotaxi 線 6 全球新增車輛 ≥ 線 1a 美國（2030，三情境）", f"=IF(COUNTIF('零組件_分母'!C{r_rtj}:E{r_rtj},\"超過\")=0,\"OK\",\"FAIL\")", "美國以外是線 6 的假設值，本項必然成立"))
s.widths([40, 44, 14, 14, 14, 14, 14, 14])

# ---------------------------------------------------------------- 人形_零組件份額
s = Sh("人形_零組件份額")
s.title("人形：零組件個股自設的情境 B 份額")
s.note("恆等式：同一零組件、同一分母口徑，Σ 份額 ≤ 100%。分母口徑不同的份額不相加（例如支數份額與金額份額）。份額為各模型 In 頁情境 B 的值（多數是 2030 年或穩態），全部 [Assumed]；支數與顆數未校準。")
s.head(["零組件", "分母口徑", "公司", "來源模型", "In 頁鍵", "模型內的說明", "情境 B 份額"])
f0 = s.r
for g, den, n, fn, k, v, desc in SHARES:
    s.row([g, den, n, fn, k, desc, (v, "in", "0.0%")])
f1 = s.r - 1
s.end("各家份額")
s.h("同一零組件、同一分母口徑的合計")
s.head(["零組件", "分母口徑", "已建模家數", "份額合計", "未分配（留給未建模廠商）", "是否超過 100%"])
g0 = s.r
seen = []
for g, den, *_ in SHARES:
    if (g, den) in seen:
        continue
    seen.append((g, den))
    r = s.r
    s.row([g, den, (f"=COUNTIFS($A${f0}:$A${f1},A{r},$B${f0}:$B${f1},B{r})", "f", "0"),
           (f"=SUMIFS($G${f0}:$G${f1},$A${f0}:$A${f1},A{r},$B${f0}:$B${f1},B{r})", "b", "0.0%"),
           (f"=1-D{r}", "f", "0.0%"), (f'=IF(D{r}>1,"超過","未超過")', "f", None)])
g1 = s.r - 1
s.end("合計")
CHK.append(("人形 零組件份額合計 ≤ 100%（各零組件、各分母口徑）", f"=IF(COUNTIF('人形_零組件份額'!F{g0}:F{g1},\"超過\")=0,\"OK\",\"FAIL\")", f"{len(seen)} 組"))
s.widths([28, 30, 26, 40, 12, 60, 12])

# ---------------------------------------------------------------- Robotaxi
s = Sh("Robotaxi_美國份額")
s.title("Robotaxi：美國營運商趟數份額加總（情境 B）")
s.note("恆等式：Σ 營運商份額 ≤ 100%。兩個未上市分部模型各自讀線 1a 的市場狀態；其餘營運商（Zoox 等）沒有模型，差額留給它們。中國與海外沒有市場層，本版未量測。")
s.head(["營運商", "來源模型"] + [str(y) for y in RT_Y])
rt0 = s.r
s.row(["Waymo", base("waymo")] + [(v, "in", "0.0%") for v in RT["Waymo"]])
s.row(["Tesla Robotaxi", base("tesla_robotaxi")] + [(v, "in", "0.0%") for v in RT["Tesla Robotaxi"]])
rt1 = s.r - 1
cs7 = [L(3 + j) for j in range(len(RT_Y))]
rts = s.row([("兩家合計", "b", None), ""] + [(f"=SUM({c}{rt0}:{c}{rt1})", "b", "0.0%") for c in cs7])
s.row(["留給未建模營運商", ""] + [(f"=1-{c}{rts}", "f", "0.0%") for c in cs7])
rtj = s.row(["是否超過 100%", ""] + [(f'=IF({c}{rts}>1.000001,"超過","未超過")', "f", None) for c in cs7])
s.end()
CHK.append(("Robotaxi 美國營運商份額合計 ≤ 100%（情境 B）", f"=IF(COUNTIF('Robotaxi_美國份額'!C{rtj}:I{rtj},\"超過\")=0,\"OK\",\"FAIL\")", "2026–2032"))
s.widths([24, 40, 11, 11, 11, 11, 11, 11, 11])

# ---------------------------------------------------------------- 誰讀線
s = Sh("誰讀線")
s.title("個股模型讀了哪幾條線")
s.note("判定方式：個股模型資料夾內的程式是否出現該線成品檔的路徑或檔名。「引用」不等於實際開檔取數：獨立核對估計約三分之一只是把路徑寫成出處文字、數值手抄，另有少數程式寫明未使用該線卻仍被列入。逐格判定「實際開檔取數」排入下一版；空白＝沒有引用（自設或不需要）。")
s.head(["模型（資料夾）"] + [f"線 {c}" for c, _ in LINES])
w0 = s.r
for d, flags in READS:
    s.row([d] + flags)
w1 = s.r - 1
s.row([("引用該線的模型數", "b", None)] + [(f'=COUNTIF({L(2 + j)}{w0}:{L(2 + j)}{w1},"引用")', "b", "0") for j in range(len(LINES))])
s.end()
s.h("已知自設、未讀線的關鍵變數")
s.head(["模型", "變數", "現況", "應讀"])
for r in [("tesla", "Optimus 對外交付量", "Tesla v0.4 已改讀：線 2b 出貨 × 個股份額。份額初值是前版自設路徑 ÷ 線出貨，不是獨立估計", "已完成；份額的值待專案負責人判斷"),
          ("tesla", "FSD 營收", "Tesla v0.5 已改讀線 1b v0.2 的基準路徑；該路徑目前選 Tesla 模型自己的原檔假設，數值沒有變", "已完成；基準路徑選哪一條待專案負責人判斷"),
          ("lines/smart_car（線 1b）", "Tesla 交付與在用車隊（線自估用）", "自設（年增率）；與 Tesla 模型的交付差 −1% 到 +7%", "Tesla 模型（線自估改讀後才是同一個分母）"),
          ("harmonic_drive", "每台諧波用量", "CY2032 全球人形出貨 v0.1.2 已改讀線 2b；每台用量仍自設（每台 12 顆）", "線 2b（每台 8 顆，出貨平均）"),
          ("hiwin", "全球人形出貨", "自設", "線 2b"),
          ("lines/components（線 6）", "全球輕型車、LiDAR／EMB／SBW 搭載率、AMR 銷量；Robotaxi 美國以外", "自設（人形、工業、Robotaxi 美國已在 v0.2 改讀）", "線 1b、線 3；線 1a 的中國層"),
          ("讀線 6 的個股（Schaeffler、THK、NSK 等）", "線 6 成品檔名", "寫死 v0.1 檔名", "線 6 v0.2"),
          ("fanuc、yaskawa、nabtesco、harmonic_drive、hiwin", "工業機器人需求", "建置程式未開線 2a 檔", "線 2a")]:
    s.row(list(r))
s.end()
s.widths([44, 26, 26, 34, 10, 10, 10])

# ---------------------------------------------------------------- 盤點
s = Sh("Robotaxi與FSD盤點")
s.title("Robotaxi 與 FSD（含同類功能）：尚未量測的部分")
s.note("本頁是盤點，不是量測；沿用第一次量測的內容，獨立核對只抽查過其中 9 項。")
s.head(["終端", "項目", "現況", "缺口", "缺的輸入或下一步"])
for r in [
    ("Robotaxi", "中國與海外", "線 1a 有中國成本、價格、稼動率，沒有中國滲透率與市場量；小馬、文遠的模型自己標「線未提供」", "覆蓋缺口：各模型各自設市場量", "線 1a 補中國的車隊與趟數層；海外列覆蓋缺口"),
    ("Robotaxi", "車隊 → 零組件", "線 6 v0.2：全球年新增＝線 1a 美國（2030 年基準約 3.07 萬台）＋美國以外的假設值（約 4.9 萬台）", "美國以外沒有市場層，是暫用值", "線 1a 補中國層後改讀"),
    ("Robotaxi", "實績檢驗", "監理季報可推每週付費趟數與車隊", "還沒有固定的「實績對線」檢查", "每季公布後對線的當年值"),
    ("FSD", "Tesla FSD 營收與活躍數", "Tesla v0.5 讀線 1b v0.2 的基準路徑（＝原檔假設）；線自估並列。會計年度營收：基準路徑對線自估 2027 年 −12%、2030 年 +49%、2032 年 +121%、2035 年 +265%；年末活躍數 2027 年 −15%、2030 年 +8%、2032 年 +40%、2035 年 +99%（線 1b v0.3）", "2034 年起兩條路徑差一倍以上；2027–2028 年的差來自付費戶較少，2029 年起主因是單價（原檔季單價每年 +5%；線自估月費 2030 年起持平）與滲透率（原檔每年 +5 個百分點到 60%）", "FSD 活躍數與月費的季度實績；EU、中國核准時點；線自估的交付改讀 Tesla 模型"),
    ("FSD 同類功能", "中國城市 NOA", "線 1b 有新車數路徑；小鵬、理想、地平線、Mobileye 都讀線", "未檢查 Σ 各車廠新車 ≤ 線；方案商份額未加總", "各車廠城市 NOA 交付量（多數未單獨揭露）"),
    ("FSD 同類功能", "海外非 Tesla", "線 1b 不含", "覆蓋缺口", "先盤點有哪些功能與車廠，不排除"),
    ("FSD 同類功能", "線控底盤（SBW、EMB）", "多個模型讀線 1b 的滲透率", "未以供應商實績檢驗", "供應商的 SBW／EMB 出貨實績"),
]:
    s.row(list(r))
s.end()
s.widths([16, 22, 60, 40, 44])

# ---------------------------------------------------------------- 決定與待決
s = Sh("決定與待決")
s.title("決定與待決")
s.head(["項目", "狀態", "內容"])
for r in [
    ("絲杠不一致的解法", "已決定（2026-12-02）", "線 2b 的絲杠採用比例改為隨整機廠組成變動；已在線 2b v0.2 完成（現行 v0.4）"),
    ("Tesla 的 Optimus 量", "已決定（2026-12-02）", "改為線出貨 × Tesla 份額，份額留在個股模型，初值重現前版路徑；已在 Tesla v0.4 完成，目標價與各頁數值不變"),
    ("線 6 改讀應用線", "已決定（2026-12-02）", "人形讀線 2b、工業 RV 與諧波讀線 2a、Robotaxi 美國讀線 1a；已在線 6 v0.2 完成。輕型車、AMR、Robotaxi 美國以外尚未改讀"),
    ("哈默納科人形諧波單價等五題（人形出貨與 RV 市場對帳）", "部分執行（2026-12-30：線 2b 單價改 350 美元、哈默納科單價改 6 萬日圓）", "照各題預設：情境對應採用、單價讀線、上銀可及市場取非中國部分、Nabtesco 讀顆數成長、工業減速機均價權威在線 2a"),
    ("Robotaxi 中國與海外", "已決定，未執行", "補中國市場層；海外列覆蓋缺口"),
    ("FSD 同類功能範圍", "已決定，未執行", "先量測中國城市 NOA；海外列覆蓋缺口並盤點，不排除"),
    ("工業機器人", "已決定（2026-12-02）", "只納入零組件層的工業需求（零組件_分母頁）；整機層暫緩"),
    ("工業諧波的量（新發現，待對帳）", "待決", "線 2a 的工業諧波需求 2026 年約 250 萬顆；線 6 的產能錨點引用「2024 年全球工業用諧波消費 121.87 萬台」。兩個出處差約 1.9 倍，線 6 的諧波稼動（2030 年基準 204%）不能解讀為缺貨；對帳後約在 100%–170% 之間，2026→2030 年的上升來自人形需求成長對上假設的產能年增率。同一個錨點也是線 6 諧波單價上界的依據，對帳也會影響諧波市場規模。便宜的第一步：用哈默納科揭露的營收 ÷ 均價，看全球工業諧波是 120 萬還是 230 萬顆的量級"),
    ("RV 市場（新發現）", "待決", "線 6 改讀線 2a 後 RV 需求約減半（2026 年 204 萬 → 98 萬顆）：線 2a 每台非協作機器人只算 1.70 顆（多關節占比 0.71 × 採 RV 底座占比 0.65 × 3.5 顆 × 替換係數 1.05），線 6 v0.1 假設每台 3.5 顆。線 6 的 RV 產能沒有重新校準，「過剩風險」旗標不能解讀。讀線 6 RV 市場的個股改讀後會受影響"),
    ("基準規格", "已決定，未執行", "絲杠以 3,900 N 級、諧波以 110 N·m 級為基準，其他規格換成當量才相加；當量係數的輸入未取得，數字仍標未校準"),
    ("諧波是否比照絲杠處理", "已決定（2026-12-02）", "比照絲杠，採用比例隨整機廠組成變動；已在線 2b v0.3 完成"),
    ("每台絲杠支數與旋轉關節數", "已決定（2026-12-02）", "絲杠基準維持 14 支、10 支列低情境；旋轉關節基準維持 16 個、14 個列敏感度；已在線 2b v0.4 完成。110 N·m 級用途維持推定"),
    ("Tesla 份額的值（原「龍頭占比的初值」）", "待決", "份額已搬進 Tesla v0.4，初值仍是重現前版路徑的商。檢視結果：(1) 基準情境 2032–2034 年 Tesla 占全球人形出貨超過 50%（2033 年 54.6%），全球出貨含中國小型機；(2) 2029–2035 年基準情境的份額高於高情境（2030 年 40.0% 對 36.0%）；(3) 三個情境都在 2032–2033 年見頂後下降。三點都來自「兩條各自設定的路徑相除」，沒有獨立證據支持這個形狀。預設維持現值；改值會同時動到 Tesla 目標價與線 2b 的絲杠、諧波需求"),
    ("FSD 路徑改讀線 1b", "已決定（2026-12-02）", "線 1b v0.2 新增逐年到 2035 的 FSD 頁（基準路徑＋線自估），Tesla v0.5 讀基準路徑；專案負責人指示照預設，基準路徑先選原檔路徑，目標價不變"),
    ("Waymo 2026 年每英里價格的高值", "待決", "Robotaxi 線 v0.2.1 把 Obi 2026-01 報告的單位價改回原文的每公里（Waymo 5.72、Tesla 1.99 美元／公里，約每英里 9.2 與 3.2）；v0.2 曾誤記為每英里。Waymo 2026 年價格高值 5.7 原取自誤記的值，數值未改、依據改為假設。可選：維持 5.7；改為每趟車資 ÷ CPUC 每趟付費英里的約 5.3（灣區車資對加州里程、期間不同、分母含假設的付費占比，口徑混合；每趟里程若用 3.4 英里則約 5.8）；改為 Obi 每公里平均換算的約 9.2（Obi 未說明算法，短程權重可能偏高）。這個值同時決定 2028 年高值（2026 與 2030 的平均：現為 4.85，改 5.3 時 4.65，改 9.2 時 6.6）與線的下游取數高欄；不影響基準與任何恆等式。另一個下游影響：Tesla Robotaxi 個股模型 v0.3 的 2026 年每趟付費英里起點 4.11 取自同一個已作廢的單位反推，重建時須另找依據，對目標價的影響尚未量測。"),
    ("FSD 基準路徑選哪一條", "待決", "原檔路徑的 FSD 營收 2035 年約 298 億美元，線自估約 120 億（低 24 億、高 290 億）。量測（把 Tesla 模型的 FSD 營收換成線自估後整本重算）：加權目標價 83.45 → 線自估低 49.06／基準 56.87／高 73.54，評等都不變。兩條路徑都以假設為主；可觀察的是 FSD 活躍數季增與實際月費"),
]:
    s.row(list(r))
s.end()
s.widths([44, 22, 100])

# ---------------------------------------------------------------- Checks
s = Sh("Checks")
s.title("恆等式檢查")
s.note("OK＝假設之間不矛盾；FAIL＝兩個模型不能同時成立，需要回到模型去改。FAIL 是量測結果，不是本檔的錯誤。")
s.head(["#", "檢查", "結果", "備註"])
c0 = s.r
for i, (lab, f, memo) in enumerate(CHK, 1):
    s.row([i, lab, (f, "b", None), memo])
c1 = s.r - 1
s.row(["", ("FAIL 項數", "b", None), (f'=COUNTIF(C{c0}:C{c1},"FAIL")', "b", "0"), ""])
s.end()
s.widths([5, 60, 10, 40])
wb.defined_names["RB_FailCount"] = openpyxl.workbook.defined_name.DefinedName("RB_FailCount", attr_text=f"'Checks'!$C${c1 + 1}")
wb.defined_names["RB_CheckCount"] = openpyxl.workbook.defined_name.DefinedName("RB_CheckCount", attr_text=f"'Checks'!$A${c1}")

# 摘要用具名範圍（展示頁讀）
u = USE["B"]
sm = SUM["B"]
for nm, ref in [("RB_B_Sum5_2030", f"'人形_各家加總'!$G${sm[1] + 2}"), ("RB_B_Tesla_2030", f"'人形_各家加總'!$G${sm[1] + 3}"),
                ("RB_B_ScrewRatio_2030", f"'人形_單一廠用量'!$F${u['r1']}"), ("RB_B_ScrewRatio_2032", f"'人形_單一廠用量'!$H${u['r1']}"),
                ("RB_B_HarmRatio_2032", f"'人形_單一廠用量'!$H${u['rh']}"), ("RB_C_ScrewRatio_2030", f"'人形_單一廠用量'!$F${USE['C']['r1']}"), ("RB_B_L6vsL2b_2030", f"'人形_單一廠用量'!$F${u['r26']}"),
                ("RB_B_Adopt_2030", f"'人形_單一廠用量'!$F${u['ad']}"), ("RB_B_ScrewDemand_2030", f"'人形_單一廠用量'!$F${u['sd']}"),
                ("RB_RT_Sum_2030", f"'Robotaxi_美國份額'!$G${rts}"), ("RB_B_HarmHumShare_2030", f"'零組件_分母'!$F${DEN['B']['hp']}"),
                ("RB_ScrewPriceSpread", f"'基準規格'!$C${r_s_ratio}"), ("RB_HarmPriceSpread", f"'基準規格'!$C${r_h_ratio}")]:
    wb.defined_names[nm] = openpyxl.workbook.defined_name.DefinedName(nm, attr_text=ref)

# 版面索引（展示頁依它排版）
ws = wb.create_sheet("_layout")
ws.append(["sheet", "kind", "r1", "r2", "ncols", "text"])
for row in LAY:
    ws.append(list(row))
ws.sheet_state = "hidden"

os.makedirs(os.path.dirname(OUT), exist_ok=True)
for old in glob.glob(os.path.join(HERE, "dist", "*_Robonomics_*.xlsx")):
    if old != OUT:
        os.remove(old)
wb.save(OUT)

# LibreOffice 重算並寫回（讓下游與展示頁能以 data_only 讀到快取值）
tmp = tempfile.mkdtemp()
src = os.path.join(tmp, "in.xlsx")
shutil.copy(OUT, src)
outd = os.path.join(tmp, "out")
os.makedirs(outd)
subprocess.run(["soffice", "--headless", "--calc", "--convert-to", "xlsx", "--outdir", outd, src], check=True, capture_output=True, timeout=300)
shutil.copy(os.path.join(outd, "in.xlsx"), OUT)
print(OUT)
