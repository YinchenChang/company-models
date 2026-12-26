"""實體 AI 地圖 — 資料活頁簿（事實與判斷的權威位置）。

讀：data/*.csv（產業地位、暫停評等、把握、收盤價）、physical_ai/lines/*/dist（六條線成品）、physical_ai/<公司>/dist（個股模型成品）、
    markets/invest_map/dist/data.json（跨圖個股：主圖 AI 算力地圖的模型目標價）。
寫：dist/<日期>_實體AI地圖_資料_v<版>.xlsx。黃底＝判斷輸入（評等門檻、權重）；其餘為抄錄值或公式，每格附出處（檔案｜工作表!儲存格）。
用法：python3 physical_ai/map/build_xlsx.py
"""
import csv, glob, json, os, re
import openpyxl
import sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import judge
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VERSION = "v0.8.29"
DATE = "20261226"
OUT = os.path.join(HERE, "dist", f"{DATE}_實體AI地圖_資料_{VERSION}.xlsx")
YEL = PatternFill("solid", fgColor="FFF2CC")
HDR = PatternFill("solid", fgColor="DDEBF7")
BOLD = Font(bold=True)
BLUE = Font(color="0000FF")


def rcsv(name):
    with open(os.path.join(HERE, "data", name), encoding="utf-8") as f:
        return list(csv.DictReader(f))


def latest(folder, pat):
    fs = sorted(glob.glob(os.path.join(ROOT, folder, "dist", pat)))
    if not fs:
        raise SystemExit(f"找不到 {folder}/dist/{pat}")
    return fs[-1]


def rel(p):
    return os.path.relpath(p, ROOT)


# ------------------------------------------------------------------ 六條線重點數字
# (線代碼, 資料夾, 查列方式, 鍵, 年, 欄(低,基準,高), 顯示標籤, 單位, 格式, 低高怎麼讀, 補充)
# 查列方式 id＝下游取數欄 A 代號；name＝欄 A 名稱（可加年份）；idv＝每列一個值，鍵用「|」分開低|基準|高；sens＝敏感度頁（低值、高值兩端）
PE = "占美國叫車趟數"
LINES = [
    ("1", "id", "RT_CPM_WAYMO_2030", None, "CDE", "Waymo 每付費英里全成本 2030", "美元", "usd2", "樂觀～悲觀", "含研發與平台費用"),
    ("1", "id", "RT_CPM_TSLA_FLEET_2030", None, "CDE", "Tesla 車隊每付費英里全成本 2030", "美元", "usd2", "樂觀～悲觀", "含研發與平台費用"),
    ("1", "id", "RT_PRICE_2030", None, "CDE", "Robotaxi 全美平均每英里車資 2030", "美元", "usd2", "高滲透～低滲透", "模型假設逐年降價"),
    ("1", "id", "RT_OPPRICE_WAYMO_2030", None, "CDE", "Waymo 自家每英里車資 2030", "美元", "usd2", "低價～高價", ""),
    ("1", "id", "RT_OPPRICE_TSLA_MY_2030", None, "CDE", "Tesla Model Y 自家每英里車資 2030", "美元", "usd2", "低價～高價", ""),
    ("1", "id", "RT_OPPRICE_TSLA_CC_2030", None, "CDE", "Tesla Cybercab 自家每英里車資 2030", "美元", "usd2", "低價～高價", ""),
    ("1", "id", "RT_PEN_2030", None, "CDE", "美國 Robotaxi 滲透率 2030", PE, "pct", "低～高", ""),
    ("2", "name", "中國城市 NOA 滲透率", 2026, "CDE", "中國城市 NOA 滲透率 2026", "占中國新車", "pct", "低～高", ""),
    ("2", "name", "中國城市 NOA 滲透率", 2030, "CDE", "中國城市 NOA 滲透率 2030", "占中國新車", "pct", "低～高", ""),
    ("2", "name", "每車智能內容（中國新車平均）", 2026, "CDE", "中國新車每車智能內容 2026", "美元", "f0", "低～高", ""),
    ("2", "name", "每車智能內容（中國新車平均）", 2030, "CDE", "中國新車每車智能內容 2030", "美元", "f0", "低～高", "SBWNOTE"),
    ("2", "name", "FSD 活躍數（年末，含早期買斷）", 2030, "CDE", "Tesla FSD 活躍數 2030", "百萬", "f1", "低～高", "FSDNOTE_ACT"),
    ("2", "name", "FSD 年末年化營收", 2030, "CDE", "Tesla FSD 年化營收 2030", "十億美元", "f1", "低～高", "FSDNOTE_REV"),
    ("2", "name", "中國線控轉向（SBW）滲透率", 2026, "CDE", "中國線控轉向裝車率 2026", "占中國新車", "pct", "低～高", "依上半年上險統計"),
    ("2", "name", "中國線控轉向（SBW）滲透率", 2030, "CDE", "中國線控轉向裝車率 2030", "占中國新車", "pct", "低～高", "由已定點車型推估"),
    ("2", "name", "中國 SBW 市場", 2030, "CDE", "中國線控轉向市場 2030", "億人民幣", "f0", "低～高", "整套價值"),
    ("3", "idv", "IR.payback.cn6ax", None, "E", "國產六軸回本期（中國工廠）", "年", "f1", "", ""),
    ("3", "idv", "IR.payback.cncobot", None, "E", "國產協作型回本期（中國工廠）", "年", "f1", "", ""),
    ("3", "idv", "IR.payback.for6ax", None, "E", "外資六軸回本期（中國工廠）", "年", "f1", "", ""),
    ("3", "idv", "IR.inst.global.2026.lo|IR.inst.global.2026.base|IR.inst.global.2026.hi", None, "E", "全球工業機器人裝機 2026", "台", "f0", "低～高", ""),
    ("3", "idv", "IR.inst.global.2030.lo|IR.inst.global.2030.base|IR.inst.global.2030.hi", None, "E", "全球工業機器人裝機 2030", "台", "f0", "低～高", ""),
    ("3", "idv", "IR.share.cobot.2026.lo|IR.share.cobot.2026.base|IR.share.cobot.2026.hi", None, "E", "協作型占比 2026", "占全球裝機台數", "pct", "低～高", ""),
    ("3", "idv", "IR.share.cobot.2030.lo|IR.share.cobot.2030.base|IR.share.cobot.2030.hi", None, "E", "協作型占比 2030", "占全球裝機台數", "pct", "低～高", ""),
    ("4", "id", "HUM_CROSS_YEAR", None, "CDE", "達到 3 年回本的年份", "年", "year", "高出貨～低出貨", "HUMNOTE_X"),
    ("4", "sens", "HUM_PAYBACK_2026", None, "CDE", "2026 年回本期", "年", "yrs", "產出為工人五成～一成五", "HUMNOTE_PB"),
    ("4", "id", "HUM_PROD_REQ", None, "D", "2026 年要 3 年回本，產出需達工人的", "", "pct", "", ""),
    ("4", "id", "HUM_PRICE_2026", None, "D", "全尺寸人形售價 2026", "美元", "f0", "", ""),
    ("4", "id", "HUM_PRICE_2030", None, "CDE", "全尺寸人形售價 2030", "美元", "f0", "出貨多～出貨少", ""),
    ("4", "id", "HUM_BOM_2026", None, "CDE", "每台材料成本（BOM）2026", "美元", "f0", "零件單價全低～全高", ""),
    ("4", "id", "HUM_BOM_2030", None, "CDE", "每台材料成本（BOM）2030", "美元", "f0", "出貨多～出貨少", "低高定義與 2026 不同"),
    ("4", "id", "SHIP_2030", None, "CDE", "全球人形出貨 2030", "台", "f0", "低～高", "含小型機"),
    ("5", "id", "WH_AMR_PAYBACK", None, "CDE", "每台搬運機器人（AMR）回本期", "年", "f1", "樂觀～悲觀", ""),
    ("5", "id", "WH_ASRS_PAYBACK", None, "CDE", "立體倉儲（AS/RS）回本期", "年", "f1", "樂觀～悲觀", ""),
    ("5", "id", "WH_COST_MANUAL", None, "CDE", "人工揀貨每行成本", "美元", "usd2", "低～高", "每行＝訂單上的一個品項"),
    ("5", "id", "WH_COST_AMR", None, "CDE", "AMR 每行成本", "美元", "usd2", "樂觀～悲觀", ""),
    ("5", "id", "WH_COST_ASRS", None, "CDE", "AS/RS 每行成本", "美元", "usd2", "樂觀～悲觀", ""),
    ("5", "id", "WH_HUMANOID_COST_HR", None, "CDE", "人形每人工小時成本（用租的）2026", "美元", "f0", "樂觀～悲觀", "WHNOTE_H"),
    ("6", "name", "零組件不重複合計 2030", None, "BCD", "五條線零組件合計 2030", "百萬美元", "f0", "低～高", "不含靈巧手、運算、電池"),
    ("6", "name", "人形占 2030 不重複合計比重（基準）", None, "C", "合計中人形占 2030", "", "pct", "", ""),
    ("6", "name", "諧波減速機市場規模 2030", None, "BCD", "諧波減速機市場 2030", "百萬美元", "f0", "低～高", ""),
    ("6", "name", "諧波需求中人形占比 2030（基準）", None, "C", "諧波需求中人形占 2030", "", "pct", "", ""),
    ("6", "name", "行星滾柱絲杠市場規模 2030（基準單價口徑＝覓途）", None, "BCD", "行星滾柱絲杠市場 2030", "百萬美元", "f0", "低～高", ""),
    ("6", "name", "RV 減速機市場規模 2030", None, "BCD", "RV 減速機市場 2030", "百萬美元", "f0", "低～高", "RVNOTE"),
    ("6", "name", "LiDAR 市場規模 2030", None, "BCD", "LiDAR 市場 2030", "百萬美元", "f0", "低～高", "中國以外的搭載率沒有來源，可能偏高"),
]
FOLDER = {"1": "lines/robotaxi", "2": "lines/smart_car", "3": "lines/industrial_robot", "4": "lines/humanoid", "5": "lines/warehouse", "6": "lines/components"}
LINE_META = {"1": ("Robotaxi", "每英里成本何時低於價格與自有車成本？"), "2": ("智慧車（四輪機器人）", "自駕滲透率 × 每車智能內容"),
             "3": ("工業機器人（含協作）", "回本期是否已低於客戶門檻？協作型占比會不會上升？"), "4": ("人形機器人（硬體）", "每台 BOM、售價與回本期何時跨過門檻？"),
             "5": ("倉儲物流自動化（AMR、AS/RS）", "每訂單行成本與回本期"), "6": ("共用零組件", "減速機、絲杠、馬達、感測：誰供應哪幾條線？")}
# v0.2（2026-11-17）：線號改 1–6（前五為應用端、6 為共用零組件；產業地位活頁簿的「所屬線」原文 1a／1b／2a／2b／3 不改，地圖以 data/map_groups.csv 分組）


def open_lines():
    out = {}
    for code, folder in FOLDER.items():
        f = latest(os.path.join("physical_ai", folder), "*.xlsx")
        out[code] = judge.Line(f, rel, openpyxl.load_workbook(f, data_only=True))
    return out


def line_values(LN):
    out = []
    S, C, H, W = LN["2"], LN["6"], LN["4"], LN["5"]
    yr_row = lambda X, nm, y: next(r for r in range(1, X.ds.max_row + 1) if X.ds.cell(r, 1).value == nm and str(X.ds.cell(r, 2).value) == str(y))
    dyn = {"FSDNOTE_ACT": f"智慧車線估計；Tesla 個股模型用 {S.ds.cell(yr_row(S, 'FSD_ACT 基準路徑：FSD 活躍數（年末）', 2030), 4).value:.1f}",
           "FSDNOTE_REV": f"智慧車線估計的年末年化；Tesla 個股模型全年營收 {S.ds.cell(yr_row(S, 'FSD_REV_FY 基準路徑：FSD 營收（會計年度）', 2030), 4).value / 1000:.1f}",
           "RVNOTE": f"工業機器人線用另一種單價算是 {C.base('對照：工業 RV 市場 2030（線 2a 均價口徑）', 'C'):,.0f}"}
    ic = S.wb["計算"]; r0 = S.lab("計算", "情境：基準（讀輸入頁 E 欄）"); c30 = next(c for c in range(3, 10) if str(ic.cell(r0 + 1, c).value) == "2030")
    chas = ic.cell(S.lab("計算", "每車線控底盤增量（新車平均；相對既有 EPS／EHB）", start=r0), c30).value; tot = ic.cell(S.lab("計算", "每車智能內容（新車平均，式 A）", start=r0), c30).value
    hx = H.ds; rx = H.row("HUM_CROSS_YEAR"); hv = lambda k: H.wb["輸入"].cell(H.lab("輸入", k), 9).value
    xt = lambda v: f"{int(v)} 年" if isinstance(v, (int, float)) else str(v).replace(" 後", " 年後")
    dyn.update(SBWNOTE=f"其中線控底盤 {chas:,.0f} 美元（{chas / tot * 100:.0f}%），只算比傳統系統多出的部分",
               HUMNOTE_X=f"取代美國倉儲工人；高出貨情境 {xt(hx.cell(rx, 5).value)}，低出貨情境 {xt(hx.cell(rx, 3).value)}",
               HUMNOTE_PB=f"基準：產出為工人的 {hv('prod') * 100:.0f}%、一人監看 {hv('sup'):g} 台、時薪 {hv('wage_us'):.0f} 美元",
               WHNOTE_H=f"工人每小時 {W.base('WH_W_LOADED_US'):.0f} 美元；未計監看人力")
    for code, how, key, yr, cols, lab, unit, fmt, dirn, note in LINES:
        X = LN[code]
        if how == "idv":
            ks = key.split("|"); rs = [X.row(k) for k in ks]
            v = [X.ds[f"E{r}"].value for r in rs]
            vals = v if len(v) == 3 else [None, v[0], None]
            src = f"{X.f}｜下游取數!" + "、".join(f"E{r}" for r in rs)
        else:
            r = yr_row(X, key, yr) if yr else X.row(key)
            v = [X.ds[f"{c}{r}"].value for c in cols]
            vals = v if len(v) == 3 else [None, v[0], None]
            src = f"{X.f}｜下游取數!{cols[0]}{r}" + (f":{cols[-1]}{r}" if len(cols) > 1 else "")
            if how == "sens":      # 低高取敏感度頁第 1 名變數（相對人工生產力）兩端的回本期
                r6 = X.lab("敏感度", "相對人工生產力", key_col=2); ws = X.wb["敏感度"]
                vals = [ws.cell(r6, 5).value, vals[1], ws.cell(r6, 6).value]
                src = f"{X.f}｜下游取數!D{r}；敏感度!E{r6}:F{r6}"
        if not isinstance(vals[1], (int, float)):
            raise SystemExit(f"{src} 不是數值：{vals}")
        lo, hi = vals[0], vals[2]
        if isinstance(lo, (int, float)) and isinstance(hi, (int, float)):
            lo, hi = min(lo, hi), max(lo, hi)      # 一律由小到大；方向寫在「低高怎麼讀」
            if not lo <= vals[1] <= hi:
                raise SystemExit(f"{lab} 基準不在低高之間：{vals}")
        else:
            lo = hi = None
            if len(cols) == 3:      # 低或高不是數值（例如「2035 後」）：出處只指基準格，情境寫在補充
                src = f"{X.f}｜下游取數!D{r}"
        out.append(dict(code=code, lab=lab, unit=unit, fmt=fmt, lo=lo, base=vals[1], hi=hi, src=src, dirn=dirn if lo is not None else "", note=dyn.get(note, note)))
    return out


# ------------------------------------------------------------------ 個股模型（主圖＝本專案）
def find_row(ws, pats):
    for r in range(1, ws.max_row + 1):
        a = ws.cell(r, 1).value
        if a and any(re.match(p, str(a)) for p in pats):
            for c in (2, 3):
                v = ws.cell(r, c).value
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    return v, f"Val!{openpyxl.utils.get_column_letter(c)}{r}"
    return None, None


def named(wb, nm):
    sh, ref = list(wb.defined_names[nm].destinations)[0]
    return wb[sh][ref.replace("$", "")].value, f"{sh}!{ref.replace('$', '')}"


# 代號（產業地位 csv）→ (資料夾, 檔名樣式)
OWN = {"TSLA": ("tesla", "*Tesla個股模型_v*.xlsx"), "6324": ("harmonic_drive", "*.xlsx"), "6268": ("nabtesco", "*.xlsx"),
       "2049": ("hiwin", "*.xlsx"), "6954": ("fanuc", "*.xlsx"), "6506": ("yaskawa", "*.xlsx"),
       # 第二批（2026-11-23）
       "MBLY": ("mobileye", "*.xlsx"), "9660": ("horizon", "*.xlsx"), "PONY": ("pony", "*.xlsx"), "9880": ("ubtech", "*.xlsx"), "UNITREE": ("unitree", "*.xlsx"), "2590": ("geekplus", "*.xlsx"), "SYM": ("symbotic", "*.xlsx"), "1316": ("nexteer", "*.xlsx"), "6481": ("thk", "*.xlsx"), "688017": ("leaderdrive", "*.xlsx"), "6273": ("smc", "*.xlsx"), "6861": ("keyence", "*.xlsx"),
       # 第三批（2026-11-24）
       "6383": ("daifuku", "*.xlsx"), "003021": ("zhaowei", "*.xlsx"), "WRD": ("weride", "*.xlsx"), "6471": ("nsk", "*.xlsx"), "NOVT": ("novanta", "*.xlsx"), "AUTO": ("autostore", "*.xlsx"), "KGX": ("kion", "*.xlsx"), "300124": ("inovance", "*.xlsx"), "601100": ("hengli", "*.xlsx"), "RRX": ("regal_rexnord", "*.xlsx"), "603501": ("omnivision", "*.xlsx"), "2382.HK": ("sunny", "*.xlsx"), "603667": ("wuzhou", "*.xlsx"), "603728": ("moons", "*.xlsx"), "002050": ("sanhua", "*.xlsx"), "601689": ("tuopu", "*.xlsx"), "002747": ("estun", "*.xlsx"), "2498": ("robosense", "*.xlsx"), "HSAI": ("hesai", "*.xlsx"),
       # 第四批（2026-11-29）
       "SHA0": ("schaeffler", "*.xlsx"), "6594": ("nidec", "*.xlsx"), "688322": ("orbbec", "*.xlsx"), "002472": ("shuanghuan", "*.xlsx"), "9868": ("xpeng", "*.xlsx"), "2015": ("li_auto", "*.xlsx"), "011070": ("lg_innotek", "*.xlsx"), "277810": ("rainbow_robotics", "*.xlsx"), "3665": ("bizlink", "*.xlsx"), "603596": ("bethel", "*.xlsx"), "603662": ("keli", "*.xlsx"), "6474": ("nachi", "*.xlsx"), "4585": ("techman", "*.xlsx"), "454910": ("doosan_robotics", "*.xlsx"), "2432": ("dobot", "*.xlsx"), "2464": ("mirle", "*.xlsx"), "4576": ("hiwin_mikro", "*.xlsx"), "1504": ("teco", "*.xlsx"), "012330": ("hyundai_mobis", "*.xlsx"), "7012": ("khi", "*.xlsx"), "006400": ("samsung_sdi", "*.xlsx"), "373220": ("lges", "*.xlsx"), "OCDO": ("ocado", "*.xlsx"), "OUST": ("ouster", "*.xlsx"), "3008": ("largan", "*.xlsx"), "3406": ("gseo", "*.xlsx"), "1536": ("hota", "*.xlsx"), "1597": ("chieftek", "*.xlsx"), "002896": ("zhongda", "*.xlsx"), "603009": ("beite", "*.xlsx"), "300580": ("bester", "*.xlsx"), "300007": ("hanwei", "*.xlsx")}
OWN.update({
    # 第五批（2026-12-07；大型集團以分部估值併回集團）
    "6758": ("sony", "*.xlsx"), "BIDU": ("baidu", "*.xlsx"), "1211": ("byd", "*.xlsx"), "005380": ("hyundai_motor", "*.xlsx"), "300750": ("catl", "*.xlsx"), "000333": ("midea", "*.xlsx"), "6902": ("denso", "*.xlsx"),
    # 第六批（2026-12-07）
    "1810": ("xiaomi", "*.xlsx"), "002475": ("luxshare", "*.xlsx"), "6752": ("panasonic", "*.xlsx"), "UBER": ("uber", "*.xlsx"),
})
SEGM = {"WAYMO": ("waymo", "*.xlsx"), "TSLA-RT": ("tesla_robotaxi", "*.xlsx")}
# 跨圖：產業地位代號 → 算力地圖代號
CROSS = {"NVDA-C": "NVDA", "2330": "2330", "AMZN": "AMZN", "TER": "TER", "2308": "2308", "2317": "2317", "QCOM": "QCOM"}   # QCOM：2026-12-21 起讀 AI 算力地圖的 qualcomm/ 模型
CCY_B5 = {"6758": "JPY", "BIDU": "USD", "1211": "HKD", "005380": "KRW", "300750": "CNY", "000333": "CNY", "6902": "JPY", "1810": "HKD", "002475": "CNY", "6752": "JPY", "UBER": "USD"}
TP_PATS = [r"^目標價（DCF 與", r"^加權目標價"]
GATE_PATS = [r"^入不敷出判定用"]
CCY = {"TSLA": "USD", "6324": "JPY", "6268": "JPY", "2049": "TWD", "6954": "JPY", "6506": "JPY",
       "MBLY": "USD", "9660": "HKD", "PONY": "USD", "9880": "HKD", "UNITREE": "CNY", "2590": "HKD", "SYM": "USD", "1316": "HKD", "6481": "JPY", "688017": "CNY", "6273": "JPY", "6861": "JPY",
       "6383": "JPY", "003021": "CNY", "WRD": "USD", "6471": "JPY", "NOVT": "USD", "AUTO": "NOK", "KGX": "EUR", "300124": "CNY", "601100": "CNY", "RRX": "USD", "603501": "CNY", "2382.HK": "HKD", "603667": "CNY", "603728": "CNY", "002050": "CNY", "601689": "CNY", "002747": "CNY", "2498": "HKD", "HSAI": "USD",
       "SHA0": "EUR", "6594": "JPY", "688322": "CNY", "002472": "CNY", "9868": "HKD", "2015": "HKD", "011070": "KRW", "277810": "KRW", "3665": "TWD", "603596": "CNY", "603662": "CNY", "6474": "JPY", "4585": "TWD", "454910": "KRW", "2432": "HKD", "2464": "TWD", "4576": "TWD", "1504": "TWD", "012330": "KRW", "7012": "JPY", "006400": "KRW", "373220": "KRW", "OCDO": "GBp", "OUST": "USD", "3008": "TWD", "3406": "TWD", "1536": "TWD", "1597": "TWD", "002896": "CNY", "603009": "CNY", "300580": "CNY", "300007": "CNY"}


CCY.update(CCY_B5)
# 兩種方法各自的目標價（情境加權後、進加權的那一列）
DCF_PAT = r"^DCF 目標價（情境加權"
CMP_PATS = [r"^Comparable 目標價（(?!.*未調整).*情境加權", r"^Comparable 目標價（分部加總，情境加權", r"^分部加總目標價（情境加權", r"^Comparable 目標價（.*情境加權"]


def two_methods(ws, wb, tp, f):
    """回傳 (DCF 目標價, 同業法目標價, DCF 權重, 出處)；只有一種方法的回傳 (None, None, None, 說明)。權重由加權目標價反解並驗證落在 0–1。"""
    d = c = dr = cr = None
    def val(r):
        v = [ws.cell(r, k).value for k in range(2, 8)]
        v = [x for x in v if isinstance(x, (int, float)) and not isinstance(x, bool)]
        return v[0] if v else None
    for r in range(1, ws.max_row + 1):
        a = str(ws.cell(r, 1).value or "")
        if d is None and re.match(DCF_PAT, a):
            d, dr = val(r), r
        if d is None and a.startswith("DCF 情境目標價"):      # 發那科：同列依序為情境 A、B、C、加權
            d, dr = ws.cell(r, 5).value, r
    for pat in CMP_PATS:
        for r in range(1, ws.max_row + 1):
            a = str(ws.cell(r, 1).value or "")
            if c is None and re.match(pat, a) and "未調整）" not in a.split("×")[0][:28] and val(r) is not None:
                c, cr = val(r), r
    if c is None:
        for r in range(1, ws.max_row + 1):
            if str(ws.cell(r, 1).value or "").startswith("Comparable（相對倍數調整後，進加權）"):
                c, cr = ws.cell(r, 5).value, r
    if d is None or c is None:
        return None, None, None, f"{rel(f)}｜Val 只有一種方法（分部加總）"
    w = (tp - c) / (d - c) if abs(d - c) > 1e-9 else 0.5
    if not -0.02 <= w <= 1.02:
        raise SystemExit(f"{rel(f)}：DCF {d}（列 {dr}）與同業法 {c}（列 {cr}）還原不了加權目標價 {tp}（權重 {w:.2f}）")
    return d, c, w, f"{rel(f)}｜Val 列 {dr}、{cr}"


def own_models():
    out = {}
    for tk, (folder, pat) in OWN.items():
        f = latest(os.path.join("physical_ai", folder), pat)
        wb = openpyxl.load_workbook(f, data_only=True)
        V = wb["Val"]
        tp, tps = find_row(V, TP_PATS)
        gate, gs = find_row(V, GATE_PATS)
        mpx, mps = named(wb, "px")
        mpd, _ = named(wb, "px_date")
        if tp is None or gate is None:
            raise SystemExit(f"{rel(f)} 抽不到目標價或收支關卡")
        d, c, w, ms = two_methods(V, wb, tp, f)
        out[tk] = dict(dcf=d, cmp=c, w=w, msrc=ms, file=rel(f), tp=tp, tp_src=f"{rel(f)}｜{tps}", gate=gate, gate_src=f"{rel(f)}｜{gs}",
                       mpx=mpx, mpx_src=f"{rel(f)}｜{mps}", mpd=str(mpd)[:10], ccy=CCY[tk])
    return out


def seg_models():
    """未上市分部：三情境加權與中間情境都列；說明文字的數字由模型帶入。"""
    out = {}
    f = latest("physical_ai/waymo", "*.xlsx"); wb = openpyxl.load_workbook(f, data_only=True)
    d = {}
    for k in ("eq_C", "eq_B", "eq_w", "eq_A", "val_round", "wacc", "netcash", "_fix26"):
        v, c = named(wb, k); d[k] = (v, f"{rel(f)}｜{c}")
    fa = latest("alphabet", "*.xlsx"); wa = openpyxl.load_workbook(fa, data_only=True)["In"]
    A = {}
    for r in range(1, wa.max_row + 1):
        if wa.cell(r, 1).value in ("waymo_stake", "ob_val"):
            nums = [x for x in (wa.cell(r, c).value for c in range(4, 8)) if isinstance(x, (int, float))]
            A[wa.cell(r, 1).value] = nums[len(nums) // 2]
    yi = lambda x: f"{x * 10:,.0f} 億".replace("-", "−")      # 十億美元 → 億美元
    ask = d["val_round"][0]
    md = re.match(r"(\d{4})(\d{2})(\d{2})", os.path.basename(f))
    over = "，連樂觀情境也低於它" if d["eq_A"][0] < ask else ""
    out["WAYMO"] = dict(file=rel(f), lo=d["eq_C"], mid=d["eq_B"], base=d["eq_w"], hi=d["eq_A"], wacc=d["wacc"][0], kind="股權價值，含淨現金",
                        note=f"加權 {yi(d['eq_w'][0])}美元，只有 2026 年 2 月融資估值 {yi(ask)}的 {d['eq_w'][0] / ask * 100:.0f}%{over}。差距主要來自每年約 {yi(d['_fix26'][0])}美元固定費用要靠多大車隊攤提。"
                             + (f"模型停在 {md[1]}-{md[2]}-{md[3]}，還沒納入 12 月車隊突破 7,000 台，" if md[0] < "20261222" else "") + "不能當成 Waymo 值多少的結論。"
                             f"Alphabet 目標價不用這個數字，用融資估值（持股 {A['waymo_stake'] * 100:.0f}%、再打折，計 {yi(A['ob_val'])}美元）。")
    f = latest("physical_ai/tesla_robotaxi", "*.xlsx"); wb = openpyxl.load_workbook(f, data_only=True)
    d = {}
    for k in ("RT_VAL_LO", "RT_VAL_B", "RT_VAL_BASE", "RT_VAL_HI", "wacc", "w_A"):
        v, c = named(wb, k); d[k] = (v, f"{rel(f)}｜{c}")
    share = d["w_A"][0] * d["RT_VAL_HI"][0] / d["RT_VAL_BASE"][0]
    lean = (f"加權值幾乎全靠樂觀情境撐起來（{d['w_A'][0] * 100:.0f}% 機率、{yi(d['RT_VAL_HI'][0])}美元）；中間情境是 {yi(d['RT_VAL_B'][0])}美元。" if share > 0.8
            else f"樂觀情境占加權值 {share * 100:.0f}%；中間情境是 {yi(d['RT_VAL_B'][0])}美元。")
    out["TSLA-RT"] = dict(file=rel(f), lo=d["RT_VAL_LO"], mid=d["RT_VAL_B"], base=d["RT_VAL_BASE"], hi=d["RT_VAL_HI"], wacc=d["wacc"][0], kind="企業價值",
                          note=lean + "Tesla 個股模型讀的是三個情境值。")
    return out


def cross_models():
    d = json.load(open(os.path.join(ROOT, "markets/invest_map/dist/data.json"), encoding="utf-8"))
    by = {v["tk"]: v for v in d["valuation"]}
    out = {}
    for ptk, itk in CROSS.items():
        v = by[itk]
        out[ptk] = dict(itk=itk, tp=v["center"], tp_src=f"AI 算力地圖 {d['meta']['version']} data.json → {v['c1src']}", ccy=v["ccy"],
                        gate=v.get("gate"), gsum=v.get("gsum"), glabel=v.get("glabel"), name=v["name"], mfile=v.get("mfile"))
    return out, d["meta"]["version"]


def main():
    pos = rcsv("positions.csv"); segs = rcsv("segments.csv"); watch = rcsv("watchlist.csv"); params = rcsv("params.csv"); extra = rcsv("line_extra.csv")
    susp = {r["代號"]: r for r in rcsv("suspended.csv")}; conf = {r["代號"]: r for r in rcsv("confidence.csv")}
    prices = {r["tk"]: r for r in rcsv("prices.csv")}
    LN = open_lines(); L = line_values(LN); TH, MK, HC = judge.compute(LN); OM = own_models(); SM = seg_models(); CM, imv = cross_models()
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "說明"
    notes = [f"實體 AI 地圖 資料活頁簿 {VERSION}（{DATE[:4]}-{DATE[4:6]}-{DATE[6:]}）— 事實與判斷的權威位置；網站只呈現本檔重算後的值。",
             "黃底＝判斷輸入（可改）；其餘為抄錄值或公式；每列出處欄寫明檔案｜工作表!儲存格。",
             "產業地位的判斷在 data/positions.csv、segments.csv（data/SOURCE.md）；六條線數字只讀 physical_ai/lines/*/dist 成品；個股估值只讀個股模型成品。",
             "跨圖個股：主圖＝持有個股模型的專案所屬地圖；目標價只讀主圖模型（AI 算力地圖 data.json 所引模型儲存格）。",
             "上檔空間＝最新一份模型目標價 ÷ 最新收盤 − 1；收盤取各代號最近一個交易日（data/prices.csv；每週換價 tools/physical_px，個股模型不重算）。五級：> +50% 強力買進；+25%～+50% 買進；−25%～+25% 中立；−50%～−25% 放空；< −50% 強力放空。",
             "收支關卡：評價為買進以上且收支關卡（模型 FY2026–FY2030 自由現金流扣股利，情境 B 合計）< 0 者，最終分級改列「收支不足」；放空、強力放空、中立維持。",
             "暫停評等：data/suspended.csv 列出的公司（模型過時），最終分級改列「暫停評等」，不計入評等家數。把握：data/confidence.csv，檢查日期之後換價不會更新把握程度。"]
    for i, t in enumerate(notes, 1):
        ws.cell(i, 1, t)
    ws.column_dimensions["A"].width = 150

    # 參數（黃底判斷）
    P = wb.create_sheet("參數")
    for c, h in enumerate(["名稱", "值", "說明"], 1):
        P.cell(1, c, h).font = BOLD
    prm = [("t_sb", 0.50, "強力買進門檻（上檔空間 >）"), ("t_b", 0.25, "買進門檻（>）"), ("t_s", -0.25, "中立下緣（≥）"), ("t_ss", -0.50, "放空下緣（≥）")]
    for p in params:
        if not re.match(r"^[A-Za-z_][A-Za-z0-9_]*$", p["名稱"]):
            continue
        prm.append((p["名稱"], float(p["值"]), p.get("說明（與 AI 投資地圖相同）") or p.get("說明", "")))
    for i, (k, v, n) in enumerate(prm, 2):
        P.cell(i, 1, k); c = P.cell(i, 2, v); c.fill = YEL; c.font = BLUE; P.cell(i, 3, n)
        wb.defined_names[k] = DefinedName(k, attr_text=f"參數!$B${i}")
    P.column_dimensions["A"].width = 12; P.column_dimensions["C"].width = 60

    # 線
    W = wb.create_sheet("線")
    hd = ["線", "線名", "關鍵問題", "指標", "低", "基準", "高", "單位", "格式", "出處", "低高怎麼讀", "補充"]
    for c, h in enumerate(hd, 1):
        W.cell(1, c, h).font = BOLD; W.cell(1, c).fill = HDR
    for i, x in enumerate(L, 2):
        nm, q = LINE_META[x["code"]]
        for c, v in enumerate([x["code"], nm, q, x["lab"], x["lo"], x["base"], x["hi"], x["unit"], x["fmt"], x["src"], x["dirn"], x["note"]], 1):
            W.cell(i, c, v)
    W.column_dimensions["D"].width = 44; W.column_dimensions["J"].width = 80

    def dump(name, hdrs, rows):
        X = wb.create_sheet(name)
        for c, h in enumerate(hdrs, 1):
            X.cell(1, c, h).font = BOLD; X.cell(1, c).fill = HDR
        for i, r in enumerate(rows, 2):
            for c, v in enumerate(r, 1):
                X.cell(i, c, v)
        return X
    # 門檻、2030 市場、人形試算（judge.py 由線模型成品算出；網頁只讀這三頁）
    tk = ["id", "line", "name", "what", "lo", "base", "hi", "thr", "thr_name", "unit", "fmt", "year", "gap", "own_year", "year_lo", "year_hi", "horizon", "robust",
          "bad_ok", "thr_bad", "pay", "pay_bad", "one", "half", "both", "shifts", "prod26", "prod30", "prod_hi", "hold_year", "hold_pay", "low_prod", "low_year", "both_year", "holdsup_year", "holdprice_year", "sup26", "sup30", "sup_lo", "sup_lo_pay", "prod_x", "sup_x", "cut_x", "pay_x", "wage", "wh_prod", "one_year", "down_hi_year", "soft_hi_year", "lr_lo_year", "down_hi_name", "soft_hi_name", "lr_lo_name", "wh_hr30", "wh_wage30", "pay_ramp",
          "good_year", "opex_year", "opex0", "own0", "y0",
          "bad_year", "cost_h", "own_h", "avg_year", "avg_gap", "avg_price", "avg_bad_year", "avg_top", "hum_price", "hum_year", "hum_cost", "fleet0", "fleet1", "src"]
    dump("門檻", tk, [[x.get(k) for k in tk] for x in TH])
    dump("市場2030", ["name", "lo", "base", "hi", "note", "line", "src"], [[x[k] for k in ("name", "lo", "base", "hi", "note", "line", "src")] for x in MK])
    ys = sorted(HC[0]["vals"])
    dump("人形試算", ["key", "情形", "2026 年相對生產力", "2026 年一人看幾台", "達到門檻年份"] + [str(y) for y in ys],
         [[x["key"], x["name"], x["prod"], x["sup"], x["year"]] + [x["vals"][y] for y in ys] for x in HC])
    R1 = LN["1"]
    dump("Cybercab成本", ["年", "每付費英里全成本（基準）", "src"], [[y, *(lambda v: (v[0][0], v[1]))(R1.get(f"RT_CPM_TSLA_CC_{y}", "D"))] for y in judge.YEARS])
    # 每車智能內容的最大變數：讀智慧車線敏感度頁第 1 名，換線模型後自動跟著變
    sw = LN["2"].wb["敏感度"]; r1 = next(r for r in range(1, 40) if str(sw.cell(r, 1).value) == "1")
    if sw.cell(r1, 2).value not in judge.CAR_VARS or "中國智能內容市場 2030" not in str(sw.cell(r1 - 2, 1).value):
        raise SystemExit(f"智慧車敏感度第 1 名「{sw.cell(r1, 3).value}」沒有對應的頁面說法，請補 judge.CAR_VARS")
    extra.append({"代號": "CAR_TOP", "值": sw.cell(r1, 8).value, "說明": judge.CAR_VARS[sw.cell(r1, 2).value], "標記": "Derived", "出處": f"智慧車線模型敏感度頁第 1 名（中國智能內容市場 2030，十億美元擺幅；{sw.cell(r1, 3).value}）", "日期": ""})
    dump("補充數字", list(extra[0]), [[float(r[k]) if k == "值" else r[k] for k in r] for r in extra])

    # 地圖分組（判斷：線 6 共用零組件拆為 6A–6D；黃底）
    import csv as _csv
    GR = wb.create_sheet("地圖分組")
    grows = list(_csv.DictReader(open(os.path.join(HERE, "data", "map_groups.csv"), encoding="utf-8")))
    gh = list(grows[0].keys()) + ["標記"]
    for c, h in enumerate(gh, 1):
        GR.cell(1, c, h).font = BOLD; GR.cell(1, c).fill = HDR
    for i, r in enumerate(grows, 2):
        for c, h in enumerate(gh[:-1], 1):
            GR.cell(i, c, r[h]).fill = YEL
        GR.cell(i, len(gh), "判斷（2026-11-17；線 6 拆 6A–6D 為地圖呈現分組，不影響地位分數與估值）")
    allsub = {x for r in grows for x in r["次產業代碼"].split()}
    assert allsub == {r["代碼"] for r in segs}, ("地圖分組未涵蓋全部次產業", allsub ^ {r["代碼"] for r in segs})
    GR.column_dimensions["C"].width = 50; GR.column_dimensions["E"].width = 22

    # 次產業：零組件的占比由人形線每台 BOM 帶入，分量依級距公式；其餘為判斷（黃底）
    S = wb.create_sheet("次產業")
    sh = ["代碼", "層級", "次產業", "關鍵問題", "占比說明", "人形 BOM 占比", "占比出處", "不可替代性（1–3）", "價值鏈分量分", "依據與標記", "所屬線", "人形 BOM 對應列"]
    for c, h in enumerate(sh, 1):
        S.cell(1, c, h).font = BOLD; S.cell(1, c).fill = HDR
    srow = {}
    for i, r in enumerate(segs, 2):
        srow[r["代碼"]] = i
        for c, h in enumerate(sh, 1):
            if h in r and h not in ("不可替代性（1–3）",):
                S.cell(i, c, r[h])
        S.cell(i, 8, float(r["不可替代性（1–3）"])).fill = YEL
        if r["人形 BOM 對應列"]:
            sv, ss = judge.bom_share(LN["4"], r["人形 BOM 對應列"])
            S.cell(i, 6, sv); S.cell(i, 7, ss)
            S.cell(i, 9, f"=IF(F{i}>=vc_t1,vc_s1,IF(F{i}>=vc_t2,vc_s2,IF(F{i}>=vc_t3,vc_s3,vc_s4)))")
        else:
            S.cell(i, 9, float(r["價值鏈分量（判斷）"])).fill = YEL

    # 個股地位（分數以公式重算，與抄錄值核對）
    G = wb.create_sheet("個股地位")
    gh = ["代號", "公司", "市場", "亞太掛牌", "層級", "次產業代碼", "次產業", "所屬線", "子分類", "公司重要性", "市場位置", "次產業不可替代性", "價值鏈分量分",
          "不可替代性分", "市場位置分", "地位分數", "排名", "地圖歸屬", "地位依據", "標記", "實體 AI 營收曝險"]
    for c, h in enumerate(gh, 1):
        G.cell(1, c, h).font = BOLD; G.cell(1, c).fill = HDR
    n = len(pos)
    sc = lambda x: f"IF({x}=1,s_irr1,IF({x}=2,s_irr2,s_irr3))"
    for i, r in enumerate(pos, 2):
        vals = [r["代號"], r["公司"], r["市場"], r["亞太掛牌"], r["層級"], r["次產業代碼"], r["次產業"], r["所屬線"], r["子分類"],
                float(r["公司重要性（1–3）"]), float(r["市場位置（1–4）"]), f"=次產業!H{srow[r['次產業代碼']]}", f"=次產業!I{srow[r['次產業代碼']]}"]
        for c, v in enumerate(vals, 1):
            G.cell(i, c, v)
        G.cell(i, 14, f"=({sc(f'L{i}')}+{sc(f'J{i}')})/2")
        G.cell(i, 15, f"=CHOOSE(K{i},s_pos1,s_pos2,s_pos3,s_pos4)")
        G.cell(i, 16, f"=w_irr*N{i}+w_pos*O{i}+w_vc*M{i}")
        G.cell(i, 17, f"=RANK(P{i},$P$2:$P${n + 1},0)")
        for c, h in zip((18, 19, 20, 21), ("地圖歸屬", "地位依據", "標記", "實體 AI 營收曝險（判斷，不進分數）")):
            G.cell(i, c, r[h])

    # 估值
    V = wb.create_sheet("估值")
    vh = ["代號", "公司", "主圖", "幣別", "目標價", "目標價出處", "收盤", "收盤日", "收盤出處", "上檔空間", "估值評等", "收支關卡（情境 B 合計）", "收支出處",
          "最終分級", "模型現價", "模型現價日", "模型檔", "台股不公開目標價",
          "DCF 目標價", "同業法目標價", "DCF 權重", "DCF 上檔", "同業法上檔", "DCF 評等", "同業法評等", "兩法出處", "暫停原因", "暫停日期",
          "把握", "檢查時評等", "把握原因", "檢查日期", "檢查後變動", "變動日期"]
    for c, h in enumerate(vh, 1):
        V.cell(1, c, h).font = BOLD; V.cell(1, c).fill = HDR
    rate = lambda u: f'IF({u}>t_sb,"強力買進",IF({u}>t_b,"買進",IF({u}>=t_s,"中立",IF({u}>=t_ss,"放空","強力放空"))))'
    def tail(i, tk):      # 暫停評等與把握（CSV 清單；評等欄在換價後自動重算，把握停在檢查日期）
        if tk in susp:
            V.cell(i, 14, "暫停評等"); V.cell(i, 27, susp[tk]["原因"]); V.cell(i, 28, susp[tk]["日期"])
        if tk in conf:
            for c, h in zip((29, 30, 31, 32, 33, 34), ("把握", "檢查時評等", "原因", "檢查日期", "檢查後變動", "變動日期")):
                V.cell(i, c, conf[tk][h] or None)
    for nm, D_ in (("suspended.csv", susp), ("confidence.csv", conf)):
        bad = set(D_) - set(OM) - set(CM)
        if bad:
            raise SystemExit(f"{nm} 有不在估值頁的代號：{bad}")
    name_of = {r["代號"]: r["公司"] for r in pos}
    i = 2
    for tk, m in OM.items():
        p = prices[tk]
        row = [tk, name_of[tk], "實體 AI 地圖", m["ccy"], m["tp"], m["tp_src"], float(p["close"]), p["date"], p["source"]]
        for c, v in enumerate(row, 1):
            V.cell(i, c, v)
        V.cell(i, 10, f"=E{i}/G{i}-1"); V.cell(i, 11, "=" + rate(f"J{i}"))
        V.cell(i, 12, m["gate"]); V.cell(i, 13, m["gate_src"])
        V.cell(i, 14, f'=IF(AND(L{i}<0,OR(K{i}="強力買進",K{i}="買進")),"收支不足",K{i})')
        V.cell(i, 15, m["mpx"]); V.cell(i, 16, m["mpd"]); V.cell(i, 17, m["file"]); V.cell(i, 18, "是" if m["ccy"] == "TWD" else "否")
        V.cell(i, 26, m["msrc"])
        if m["dcf"] is not None:
            V.cell(i, 19, m["dcf"]); V.cell(i, 20, m["cmp"]); V.cell(i, 21, m["w"])
            V.cell(i, 22, f"=S{i}/G{i}-1"); V.cell(i, 23, f"=T{i}/G{i}-1"); V.cell(i, 24, "=" + rate(f"V{i}")); V.cell(i, 25, "=" + rate(f"W{i}"))
        tail(i, tk)
        i += 1
    for ptk, m in CM.items():
        p = prices[m["itk"]]
        row = [ptk, name_of[ptk], "AI 算力地圖（跨圖）", m["ccy"], m["tp"], m["tp_src"], float(p["close"]), p["date"], p["source"]]
        for c, v in enumerate(row, 1):
            V.cell(i, c, v)
        V.cell(i, 10, f"=E{i}/G{i}-1"); V.cell(i, 11, "=" + rate(f"J{i}"))
        V.cell(i, 12, m["gsum"]); V.cell(i, 13, f"AI 算力地圖 {imv} data.json：{m['gate']}；{m['glabel']}")
        V.cell(i, 14, f'=IF(AND(N(L{i})<0,OR(K{i}="強力買進",K{i}="買進")),"收支不足",K{i})')
        V.cell(i, 17, m["mfile"]); V.cell(i, 18, "是" if m["ccy"] == "TWD" else "否"); V.cell(i, 26, "依 AI 算力地圖"); tail(i, ptk)
        i += 1
    VEND = i - 1
    V.column_dimensions["F"].width = 60; V.column_dimensions["I"].width = 50

    # 未上市分部
    U = wb.create_sheet("分部")
    for c, h in enumerate(["代號", "公司", "低（情境 C）", "三情境加權", "高（情境 A）", "單位", "說明", "出處低", "出處基準", "出處高", "模型檔", "中間情境（B）", "出處中間", "折現率", "價值口徑"], 1):
        U.cell(1, c, h).font = BOLD; U.cell(1, c).fill = HDR
    for j, (tk, m) in enumerate(SM.items(), 2):
        for c, v in enumerate([tk, name_of[tk], m["lo"][0], m["base"][0], m["hi"][0], "十億美元", m["note"], m["lo"][1], m["base"][1], m["hi"][1], m["file"], m["mid"][0], m["mid"][1], m["wacc"], m["kind"]], 1):
            U.cell(j, c, v)

    # 觀察名單
    O = wb.create_sheet("觀察名單")
    oh = list(watch[0].keys())
    for c, h in enumerate(oh, 1):
        O.cell(1, c, h).font = BOLD
    for j, r in enumerate(watch, 2):
        for c, h in enumerate(oh, 1):
            O.cell(j, c, r[h])
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    wb.save(OUT)
    # LibreOffice 重算後覆寫，讓公式格帶快取值（公式格快取值檢查）
    import shutil, subprocess, tempfile
    tmp = tempfile.mkdtemp()
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir", tmp, OUT], check=True, capture_output=True)
    shutil.copy(os.path.join(tmp, os.path.basename(OUT)), OUT); shutil.rmtree(tmp, ignore_errors=True)
    print(OUT, "線指標", len(L), "個股", len(pos), "估值", VEND - 1)


if __name__ == "__main__":
    main()
