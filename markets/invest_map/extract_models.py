"""AI 算力地圖：從各公司模型成品（<公司>/dist/*.xlsx 的重算值）抽出估值欄位。

輸出 data/models_extract.json：每家公司一筆，每個數字附「檔案、工作表!儲存格」。
本程式只讀、不計算；換算（空間、分級、地位分數）在 AI算力地圖_資料.xlsx 以公式完成。

用法：python3 markets/invest_map/extract_models.py [--avgo <avgo dist xlsx 路徑>]
AVGO 模型已合併（PR #107，avgo/dist/）；預設讀 avgo/dist，--avgo 只在要改讀其他成品時使用。
v0.4（2026-10-25）：半導體 13 家改讀估值 v2 的統一列標籤（semis_v2）；舊的 Andy 合理 P/E、規則值專用讀法已移除
（v2 模型不再有「對照：以 Andy 合理 P/E」一節）。
"""
import argparse
import glob
import json
import os
import re

import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data", "models_extract.json")


def dist_xlsx(folder):
    files = sorted(glob.glob(os.path.join(ROOT, folder, "dist", "*.xlsx")))
    if len(files) != 1:
        raise SystemExit(f"{folder}/dist 應恰有一個 xlsx，實際 {len(files)}")
    return files[0]


class Book:
    def __init__(self, path):
        self.path = path
        self.rel = os.path.relpath(path, ROOT)
        self.wb = openpyxl.load_workbook(path, data_only=True)

    def rows(self, sheet):
        ws = self.wb[sheet]
        for row in ws.iter_rows():
            cells = [(c.coordinate, c.value) for c in row if c.value is not None]
            if cells:
                yield cells

    def find(self, sheet, *preds):
        """回傳第一列：各條件 (欄序, 正規式) 皆成立。欄序以非空格計。"""
        for cells in self.rows(sheet):
            ok = True
            for idx, pat in preds:
                if idx >= len(cells) or not re.search(pat, str(cells[idx][1])):
                    ok = False
                    break
            if ok:
                return cells
        raise KeyError(f"{self.rel} {sheet} 找不到 {preds}")

    def num(self, sheet, preds, k):
        """該列第 k 個數值（0 起算）與其儲存格。"""
        cells = self.find(sheet, *preds)
        nums = [(c, v) for c, v in cells if isinstance(v, (int, float)) and not isinstance(v, bool)]
        c, v = nums[k]
        return {"value": v, "cell": f"{sheet}!{c}", "file": self.rel}


def lit(value, src):
    return {"value": value, "cell": None, "file": None, "source": src}


def model_px(b, sheet, label_pat):
    """模型輸入頁的股價列：回傳 {value, cell, file, date}。"""
    cells = b.find(sheet, (1, label_pat)) if sheet == "In" else b.find(sheet, (0, label_pat))
    lbl = [v for c, v in cells if isinstance(v, str) and re.search(r"\d{4}-\d{2}-\d{2}", v)]
    nums = [(c, v) for c, v in cells if isinstance(v, (int, float))]
    c, v = nums[0]
    date = re.search(r"(\d{4}-\d{2}-\d{2})", lbl[0]).group(1) if lbl else ""
    return {"value": v, "cell": f"{sheet}!{c}", "file": b.rel, "date": date}


def first_num_row(b, sheet, pat):
    """第一個「首格符合 pat 且至少有一個數值」的列：回傳 [(儲存格, 值), ...]（只含數值）。"""
    for cells in b.rows(sheet):
        if re.search(pat, str(cells[0][1])):
            nums = [(c, v) for c, v in cells[1:] if isinstance(v, (int, float)) and not isinstance(v, bool)]
            if nums:
                return nums
    raise KeyError(f"{b.rel} {sheet} 找不到含數值的列 {pat}")


def cell(b, sheet, c, v):
    return {"value": v, "cell": f"{sheet}!{c}", "file": b.rel}


# 估值 v2（AI半導體 2026-10-25，company-models #133–#140）：Val 頁「0. 目標價」區塊的統一列標籤
V2_TP = r"^目標價（DCF 與 Comparable 加權）"
V2_DCF = r"^DCF 目標價（情境加權）"
V2_COMP = r"^Comparable 目標價（(市場主流同業法|未調整，情境加權)）"   # v0.6.40：CoreWeave v5.0（Oracle 收支型樣板）寫「未調整，情境加權」
# W2-8（2026-11-20）：tp_comp 是未調整的市場主流同業法（並列用，不進加權）；進加權的是相對倍數調整後的值，另抽成 tp_comp_adj。
# 沒有「調整後」列的模型（調整係數＝1 或樣板未分列）不產生 tp_comp_adj。
V2_COMP_ADJ = r"^(② )?Comparable 目標價（(相對倍數調整後|情境加權；相對倍數調整後)|^Comparable 目標價（情境加權）$"
# 外部稽核優化 W3-1（2026-11-23）：Oracle 收支型樣板（CoreWeave、Nebius、WhiteFiber）進加權的列名是「Comparable 目標價（情境加權）」
# （＝未調整 × rel_mult），補進 tp_comp_adj，地圖才能把「未調整」與「進加權」並列。
# 仍沒有調整後列的模型（MAG、Oracle、Meta、SpaceX：Comparable 即分部加總；ABB、MiniMax、智譜：未做相對倍數調整）
# Comparable 直接進加權，不產生 tp_comp_adj；地圖依此不標「不進加權」。
V2_CONS = r"^市場共識目標價(?!.*歷史對照)"   # v0.6.40：只作歷史對照的舊共識（CoreWeave v5.0）不讀
V2_SCEN12 = r"DCF 情境價值推到( 12 個月後|目標價時點)"          # A／B／C 三欄（部分樣板無此列 → 改讀價格帶）
V2_BAND = r"^價格帶（DCF 不如預期～順利）"          # 數值版：C 情境、A 情境
V2_OLD = r"^(規則值情境加權價|舊法隱含價（情境加權)"
V2_UP = r"^上檔空間：加權目標價"                    # 模型自算（÷ 模型現價 − 1）；網站直接引用
V2_UPC = r"^上檔空間：Comparable 目標價"
V2_TIER6 = r"^上檔空間級距"                          # 文字列（#164 起；尚未補的模型沒有）
V2_REC = r"^投資建議"                                # 文字列（#164 起；尚未補的模型沒有）                      # 舊法（參考，非目標價）


def text_cell(b, sheet, pat):
    """首格符合 pat 的列，取其後第一個文字值（投資建議、級距等）；沒有該列回傳 None。"""
    for cells in b.rows(sheet):
        if re.search(pat, str(cells[0][1])):
            for c, v in cells[1:]:
                if isinstance(v, str) and v.strip() and v.strip() not in ("—", "-", "US$", "US$B", "%", "x", "倍"):  # 跳過單位欄
                    return {"value": v.strip(), "cell": f"{sheet}!{c}", "file": b.rel}
            return None
    return None


def semis_px(b):
    """模型現價（上檔空間的分母）：Val 頁「現價（日期…）」優先；記憶體、台積電等放 In 頁。"""
    for sheet, pat in (("Val", r"^現價（\d{4}-\d{2}-\d{2}"), ("Val", r"^現價$"), ("In", r"股價（"), ("In", r"現價（"), ("Val", r"^現價（")):
        if sheet not in b.wb.sheetnames:
            continue
        try:
            return model_px(b, sheet, pat)
        except (KeyError, IndexError):
            continue
    raise KeyError(f"{b.rel} 找不到模型現價")


RECS5 = ("強力買進", "買進", "中立", "放空", "強力放空")


def coord_two(b):
    """外部稽核優化 W3-3（2026-11-23）：Coord 頁 C4 兩讀數（現行基準讀數、另一側讀數）的加權目標價與模型日評等。
    只在兩個讀數都有評等時回傳；沒有 Coord 頁或該頁不並列兩讀數（算力買賣方的 Coord 只做 C0 對帳）回傳 None。"""
    if "Coord" not in b.wb.sheetnames:
        return None
    ws = b.wb["Coord"]
    rec = tp = None
    for row in ws.iter_rows(min_col=1, max_col=3):
        a, bb, cc = row[0].value, row[1].value, row[2].value
        if not isinstance(a, str):
            continue
        if rec is None and a.startswith("投資建議") and bb in RECS5 and cc in RECS5:
            rec = row
        if a.startswith("加權目標價") and all(isinstance(x, (int, float)) and not isinstance(x, bool) for x in (bb, cc)):
            tp = row       # 取評等列之前最近的一列（NVIDIA 的 Coord 另有不相干的加權目標價列在後面）
        if rec is not None:
            break
    if rec is None or tp is None:
        return None
    g = lambda c: cell(b, "Coord", c.coordinate, c.value)
    return {"rec_cur": g(rec[1]), "rec_alt": g(rec[2]), "tp_cur": g(tp[1]), "tp_alt": g(tp[2]),
            "differ": rec[1].value != rec[2].value}


def semis_v2(b):
    """估值 v2 半導體模型：加權目標價、DCF、Comparable、共識、C 情境 DCF 價值（12 個月後）、舊法參考價、現價。"""
    out = {}
    for k, pat in (("tp", V2_TP), ("tp_dcf", V2_DCF), ("tp_comp", V2_COMP), ("tp_cons", V2_CONS),
                   ("up", V2_UP), ("up_comp", V2_UPC)):
        try:
            c, v = first_num_row(b, "Val", pat)[0]
        except KeyError:
            if k == "tp_cons":                            # v0.6.40：部分模型（CoreWeave v5.0）無市場共識目標價列
                continue
            raise
        out[k] = cell(b, "Val", c, v)
    try:
        c, v = first_num_row(b, "Val", V2_COMP_ADJ)[0]
        out["tp_comp_adj"] = cell(b, "Val", c, v)
    except KeyError:
        pass
    try:
        c, v = first_num_row(b, "Val", V2_OLD)[0]
        out["old_rule"] = cell(b, "Val", c, v)
    except KeyError:
        pass                                              # 新建模型（v0.1 起即 v2）沒有舊法
    for k, pat in (("tier6", V2_TIER6), ("rec", V2_REC)):
        t = text_cell(b, "Val", pat)
        if t:
            out[k] = t
    try:
        nums = first_num_row(b, "Val", V2_SCEN12)
        out["dcf_A"], out["dcf_C"] = cell(b, "Val", *nums[0]), cell(b, "Val", *nums[2])
    except KeyError:
        nums = first_num_row(b, "Val", V2_BAND)          # B＝C 情境、C＝A 情境
        out["dcf_C"], out["dcf_A"] = cell(b, "Val", *nums[0]), cell(b, "Val", *nums[1])
    out["model_px"] = semis_px(b)
    c4 = coord_two(b)
    if c4:
        out["coord"] = c4
    try:
        out["pe_fy28"] = [b.num("Val", [(0, r"^現價 ÷ FY2028 EPS（模型）")], i) for i in range(3)]
    except (KeyError, IndexError):
        pass
    return out


UNIT_RE = re.compile(r"^(US\$|NT\$|\$|¥|RMB ?|€|₩|CHF ?|SEK ?)(B|M|億|兆)$")


def row_unit(ws, row, upto):
    """金額列的幣別單位：先看同列數值左邊的單位欄，再看頁首標題（「十億美元」「兆韓元」）；找不到回傳空字串（呼叫端不得臆造）。"""
    for c in ws[row][:upto - 1]:
        if isinstance(c.value, str) and UNIT_RE.match(c.value.strip()):
            return c.value.strip()
    t = " ".join(str(ws.cell(r, 1).value or "") for r in (1, 2))
    for k, u in (("十億美元", "US$B"), ("US$B", "US$B"), ("兆韓元", "₩兆"), ("十億台幣", "NT$B"), ("十億新台幣", "NT$B")):
        if k in t:
            return u
    return ""


def cash_rows(b, sheet, label_pats, hdr_row=None):
    """收支關卡：回傳 {basis, label, values:[(年,值,儲存格)], file, sheet}；依序找第一個存在的列標籤。"""
    ws = b.wb[sheet]
    for pat in label_pats:
        for row in ws.iter_rows():
            v = row[0].value
            if isinstance(v, str) and re.match(pat, v):
                r = row[0].row
                hdr = hdr_row or next(rr for rr in range(1, r) if str(ws.cell(rr, 1).value or "").startswith(("項目", "ID", "編號")))
                vals = []
                for c in row[1:]:
                    yr = ws.cell(hdr, c.column).value
                    if isinstance(c.value, (int, float)) and yr not in (None, "單位") \
                            and "2025" not in str(yr) and "H20" not in str(yr) \
                            and not re.search(r"v\d|對照", str(yr)):  # 只取模型期間（2026 起）的年度欄，不含舊版對照欄
                        vals.append((str(yr), c.value, f"{sheet}!{c.coordinate}"))
                return {"label": v, "values": vals, "file": b.rel, "unit": row_unit(ws, r, row[-1].column)}
    raise KeyError(f"{b.rel} {sheet} 找不到 {label_pats}")


NI_LABELS = {"淨利", "歸屬母公司淨利", "歸母淨利", "淨利（歸屬母公司）", "淨利（不含權益證券損益）", "淨利（non-GAAP）",
             "歸屬淨利", "稅後淨利", "non-GAAP 淨利", "稅後淨利（non-GAAP）", "稅後淨利（歸屬母公司）",
             "歸屬 Intel 淨利", "稅後淨利（歸屬 ABB）"}  # 2026-11-17 新增五家的列名  # v0.5：新模型的列名；2026-10-31 加 ARM、台燿的列名


def net_income_rows(b):
    """模型只有損益時：PL 頁所有「淨利」列（各情境、各年）的數值。"""
    ws = b.wb["PL"]
    hdr = {}
    for row in ws.iter_rows():                      # 表頭列：第一格為「情境／項目」或「項目」
        if str(row[0].value or "").startswith(("情境／項目", "項目")):
            hdr = {c.column: str(c.value) for c in row if c.value is not None}
            break
    vals, seen, unit = [], set(), ""
    in_std = False                                  # 2026-11-15：「標準損益表」區塊（版面 v1.3 D 節；歷史三年實績＋E 年度）自有表頭，
    for row in ws.iter_rows():                      # 不得套第一個表頭（會把 FY2025A、FY2026A 實績當模型年）→ 整段略過，到下一個「情境」區塊為止
        v = row[0].value
        if isinstance(v, str) and v.startswith("標準損益表"):
            in_std = True
            continue
        if in_std:
            if isinstance(v, str) and v.startswith("情境"):
                in_std = False
            else:
                continue
        if isinstance(v, str) and v.strip() in NI_LABELS:
            unit = unit or row_unit(ws, row[0].row, row[-1].column)
            for c in row[1:]:
                h = hdr.get(c.column, "")
                if not isinstance(c.value, (int, float)) or not h or re.search(r"\dA$|A（|實績|說明|單位", h):
                    continue                        # 排除實績年度（FY2025A 等）
                key = (h, round(c.value, 6))
                if key in seen:                     # 同一情境在摘要與推導區塊各出現一次，只計一次
                    continue
                seen.add(key)
                vals.append((h, c.value, f"PL!{c.coordinate}"))
    return {"label": "PL 頁各情境模型年度淨利（不含實績）", "values": vals, "file": b.rel, "unit": unit}


def gap_plus_returns(b):
    """雲端模板統一口徑（2026-10-25）：營運缺口（不含融資、不含還本）＋股利＋回購。
    股東回饋可由公司自行停止，不算入不敷出；租金、利息、稅、資本支出照扣。"""
    gap = cash_rows(b, "各期收支", [r"^營運缺口（不含融資"])
    vals = [list(x) for x in gap["values"]]
    parts = ["營運缺口"]
    for pat, name in ((r"^⑧ 股利", "股利"), (r"^⑨ 回購", "回購")):
        try:
            add = cash_rows(b, "各期收支", [pat])
        except KeyError:
            continue
        amap = {y: (v, c) for y, v, c in add["values"]}
        for x in vals:
            if x[0] in amap:
                x[1] += amap[x[0]][0]
                x[2] += "＋" + amap[x[0]][1].split("!")[1]
        parts.append(name)
    label = "＋".join(parts) if len(parts) > 1 else "營運缺口（不含融資、不含還本；無股利與回購）"
    return {"basis": "現金流", "label": label,
            "values": [tuple(x) for x in vals], "file": b.rel}


def cloud(b):
    def row(lbl, k=0):
        return b.num("摘要", [(0, "^" + re.escape(lbl))], k)
    return {
        "rating": {"value": b.find("摘要", (0, r"^結論｜評等$"))[1][1], "cell": "摘要", "file": b.rel},
        "target": row("結論｜點位（加權目標價）"),
        "price": row("結論｜現價"),
        "scen_lo": row("結論｜情境區間（下緣／上緣）", 0),
        "scen_hi": row("結論｜情境區間（下緣／上緣）", 1),
        "sentence": {"value": b.find("摘要", (0, r"^結論｜結論句$"))[1][1], "cell": "摘要", "file": b.rel},
        "model_px": model_px(b, "輸入與假設", r"^現價（"),
        "cash": gap_plus_returns(b),
    }


# 半導體個股（AI半導體 模型，估值 v2）：代號 → 模型資料夾。v0.5 起 52 家（2026-10-25 Andy 18:14：個股全部接入）。
SEMIS_V2 = (("NVDA", "nvidia"), ("AVGO", "avgo"), ("AMD", "amd"), ("2454", "mediatek"), ("MRVL", "mrvl"), ("CBRS", "cbrs"),
            ("3661", "alchip"), ("3443", "guc"),
            ("000660", "skhynix"), ("005930", "samsung"), ("MU", "micron"), ("285A", "kioxia"), ("SNDK", "sndk"),
            ("ANET", "arista"), ("300308", "innolight"), ("COHR", "cohr"), ("LITE", "lite"), ("300502", "eoptolink"),
            ("2345", "accton"), ("FN", "fabrinet"), ("CRDO", "crdo"), ("ALAB", "alab"),
            ("2330", "tsmc"), ("2449", "kyec"), ("AMKR", "amkr"),
            ("4062", "ibiden"), ("2383", "emc"), ("3037", "unimicron"), ("8046", "nanya_pcb"), ("2368", "gce"), ("3189", "kinsus"), ("2802", "ajinomoto"),
            ("300476", "victory_giant"), ("002463", "wus"), ("QCOM", "qualcomm"), ("APH", "amphenol"), ("CLS", "celestica"),
            ("ASML", "asml"), ("AMAT", "amat"), ("LRCX", "lrcx"), ("KLAC", "klac"), ("6857", "advantest"),
            ("6146", "disco"), ("042700", "hanmi"), ("TER", "ter"), ("BESI", "besi"), ("6315", "towa"),
            ("7729", "accretech"),
            ("2317", "foxconn"), ("2382", "quanta"), ("3231", "wistron"), ("6669", "wiwynn"), ("DELL", "dell"),
            ("SMCI", "smci"),
            ("2308", "delta"), ("3017", "avc"), ("2301", "liteon"), ("3324", "auras"), ("3653", "jentech"),
            ("ARM", "arm"), ("3711", "ase"), ("2303", "umc"), ("5347", "vis"), ("6274", "tuc"), ("6223", "mpi"),
            ("INTC", "intc"), ("GFS", "gfs"), ("8035", "tel"), ("VRT", "vrt"), ("ABBN", "abb"),
            ("3702", "wpg"), ("8996", "kaori"))  # 2026-12-07 新增大聯大、高力；2026-10-31 新增 6 家（Andy 13:08）；2026-11-08 新增 Cerebras（Andy 21:38）；2026-11-17 新增 INTC、GFS、TEL、VRT、ABB（Andy 07:48）
MEMORY_FCF = ("000660", "005930", "MU")   # 收支關卡用 Y 頁自由現金流（其餘先用淨利，待 AI半導體 補自由現金流列）


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--avgo", help="AVGO 成品 xlsx（預設 avgo/dist）")
    a = ap.parse_args()
    out = {}

    # --- 半導體 13 家：估值 v2 通用讀法（地圖 v0.4） ---
    for tk, folder in SEMIS_V2:
        b = Book(a.avgo if (tk == "AVGO" and a.avgo) else dist_xlsx(folder))
        out[tk] = {"model": b.rel, "v2": True, **semis_v2(b)}
    for tk in MEMORY_FCF:                              # 記憶體：收支關卡用 Y 頁自由現金流
        b = Book(dist_xlsx(dict(SEMIS_V2)[tk]))
        out[tk]["cash"] = dict(basis="現金流", **cash_rows(b, "Y", [r"^自由現金流"], hdr_row=3))

    # --- 算力平台（雲端、neocloud）：一頁摘要 ---
    for tk, folder in (("MSFT", "microsoft"), ("AMZN", "amazon"), ("GOOGL", "alphabet"),
                       ("ORCL", "oracle"), ("META", "meta"), ("SPCX", "spacex"), ("CRWV", "coreweave"), ("NBIS", "nebius"), ("WYFI", "whitefiber")):
        b = Book(dist_xlsx(folder))
        if "摘要" not in b.wb.sheetnames and "Val" in b.wb.sheetnames:
            # v0.6（2026-10-27）：依「個股模型原則」重建的模型（MAG v0.3、Oracle v0.4）沿用估值 v2 列標籤；
            # 收支關卡讀 CF 頁「收支關卡：自由現金流扣股利（五年合計）」基準情境 B（A、C 列在說明）
            out[tk] = {"model": b.rel, "v2": True, "seg_model": True, **semis_v2(b)}
            # v0.6.40：Oracle 收支型樣板（CoreWeave v5.0）把收支關卡列放在 Fund 頁（「地圖收支關卡讀這一列」）
            ws = b.wb["Fund"] if ("Fund" in b.wb.sheetnames and any(isinstance(r[0].value, str) and r[0].value.startswith("收支關卡：")
                                                                    for r in b.wb["Fund"].iter_rows(max_row=10))) else b.wb["CF"]
            for row in ws.iter_rows():
                if isinstance(row[0].value, str) and (row[0].value.startswith("收支關卡：自由現金流") or row[0].value.startswith("收支關卡：FY2026–FY2030 自由現金流")):   # SpaceX 列名為「自由現金流（收支關卡口徑，五年合計）」
                    nums = [(c.coordinate, c.value) for c in row[1:] if isinstance(c.value, (int, float))][:3]
                    sheet_g = ws.title
                    # 關卡依基準情境 B 的五年合計（Andy 10-25：模型期間現金收支合計 < 0 即入不敷出）；A、C 寫進列名供對照
                    (ca, va), (cb, vb), (cc, vc) = nums
                    out[tk]["cash"] = {"basis": "現金流", "file": b.rel, "unit": row_unit(ws, row[0].row, row[-1].column) or "US$B",
                                       "label": ("自由現金流扣股利五年合計" if "扣股利" in row[0].value else "自由現金流五年合計（收支關卡口徑）") + f"（基準情境 B；A {va:,.1f}、C {vc:,.1f}）",
                                       "values": [("情境 B 五年合計", vb, f"{sheet_g}!{cb}")]}
                    break
            else:
                raise KeyError(f"{b.rel} CF／Fund 頁找不到收支關卡列")
        else:
            out[tk] = {"model": b.rel, **cloud(b)}

    # --- 模型商（上市） ---
    # v0.6.43（2026-11-15）：MiniMax v0.2.3、智譜 v0.1.6 起有 Val 頁目標價與評等（Andy 2026-11-15 決定給目標價與評等；
    # DCF（FCFF）＋同業 EV／NTM 營收，三情境加權）。讀 Val 頁具名範圍（與 Anthropic 同法），走估值 v2 讀法：
    # 中心價＝VAL_TP_W、悲觀情境＝VAL_TP_DCF_C；上檔空間與評等依最新收盤重算（模型日值只作對照）。
    # 取代舊的 MiniMax 反向檢驗折現價值（Valuation V13，v0.2.3 已無值）與智譜「未估值（反向模式）」。
    def px_day(bk):
        """模型現價日：讀 Val 頁 A 欄「現價…（YYYY-MM-DD 收盤）」標籤（2026-12-21；原本寫死 2026-11-20，每週換價後日期仍顯示舊日）。"""
        for (v,) in bk.wb["Val"].iter_rows(min_col=1, max_col=1, values_only=True):
            m = re.match(r"現價[^（]*（[^）]*?(\d{4}-\d\d-\d\d)[^）]*收盤", str(v or ""))
            if m:
                return m.group(1)
        raise KeyError(f"{bk.rel} Val 頁找不到現價日")

    def val_names(bk, px_date):
        def nm(name):
            sh, c = bk.wb.defined_names[name].attr_text.split("!")
            sh, c = sh.strip("'"), c.replace("$", "")
            v = bk.wb[sh][c].value
            if v is None:
                raise KeyError(f"{bk.rel} 具名範圍 {name} 無值")
            return cell(bk, sh, c, v)
        return {"v2": True, "tp": nm("VAL_TP_W"), "tp_dcf": nm("VAL_TP_DCF"), "tp_comp": nm("VAL_TP_Comp"),
                "tp_cons": nm("VAL_TP_Cons"), "dcf_A": nm("VAL_TP_DCF_A"), "dcf_C": nm("VAL_TP_DCF_C"),
                "up": nm("VAL_Up_W"), "up_comp": nm("VAL_Up_Comp"), "rec": nm("VAL_Rec"),
                "model_px": dict(nm("VAL_Px"), date=px_date)}
    for tk, folder in (("00100", "minimax"), ("02513", "zhipu")):
        b = Book(dist_xlsx(folder))
        out[tk] = {"model": b.rel, **val_names(b, px_day(b))}   # 現價日讀 Val 頁標籤

    # --- 收支關卡：只有損益的半導體模型 ---
    for tk, folder in SEMIS_V2:
        if tk in MEMORY_FCF:
            continue
        b = Book(a.avgo if (tk == "AVGO" and a.avgo) else dist_xlsx(folder))
        out[tk]["cash"] = dict(basis="淨利", **net_income_rows(b))
    # --- 模型商 ---
    bm = Book(dist_xlsx("minimax"))
    f06 = cash_rows(bm, "Funding", [r"^F06$"])
    f07 = {y: (v, c) for y, v, c in cash_rows(bm, "Funding", [r"^F07$"])["values"]}
    out["00100"]["cash"] = {"basis": "現金流", "file": bm.rel, "unit": f06["unit"],
                            "label": "F06 營運燒錢（經調整淨利）＋F07 算力預付與自建資本支出",
                            "values": [(y, v + f07.get(y, (0, ""))[0], c + ("＋" + f07[y][1].split("!")[1] if y in f07 else ""))
                                       for y, v, c in f06["values"]]}
    out["02513"]["cash"] = dict(basis="現金流", **cash_rows(Book(dist_xlsx("zhipu")), "Funding", [r"^F09$"]))
    out["02513"]["cash"]["label"] = "F09 自由現金流"
    # --- 未上市模型商：只取收支（無股價、無估值） ---
    for tk, folder, rowid in (("OpenAI", "openai", r"^F06$"), ("Anthropic", "anthropic", r"^F07$")):
        b = Book(dist_xlsx(folder))
        out[tk] = {"model": b.rel, "unlisted": True,
                   "cash": dict(basis="現金流", **cash_rows(b, "Funding", [rowid]))}
        out[tk]["cash"]["label"] = ("F06 " if rowid == r"^F06$" else "F07 ") + "自由現金流"
    # v0.6.39（2026-11-13）：Anthropic v0.2.0 起有估值頁（IPO 價格區間 70–78，中點 74；Andy 11-11「請依據公司IPO價格給予評等」）。
    # 讀 Val 頁具名範圍；現價＝IPO 區間中點（尚未掛牌、無外部收盤 → 價格頁退回模型現價）。
    ba = Book(dist_xlsx("anthropic"))
    if "VAL_TP_W" in ba.wb.defined_names:
        def nm(name):
            sh, c = ba.wb.defined_names[name].attr_text.split("!")
            sh, c = sh.strip("'"), c.replace("$", "")
            return cell(ba, sh, c, ba.wb[sh][c].value)
        out["Anthropic"].update({"unlisted": False, "v2": True, "ipo": False,   # v0.6.57：2026-11-19 掛牌（ANT），模型 v0.2.4 起現價＝收盤
                                 "tp": nm("VAL_TP_W"), "tp_dcf": nm("VAL_TP_DCF"), "tp_comp": nm("VAL_TP_CompAdj"),
                                 "tp_comp_adj": nm("VAL_TP_CompAdj"), "tp_comp_main": nm("VAL_TP_CompMain"), "dcf_A": nm("VAL_TP_DCF_A"), "dcf_C": nm("VAL_TP_DCF_C"),
                                 "up": nm("VAL_Up_W"), "up_comp": nm("VAL_Up_CompMain"), "rec": nm("VAL_Rating"),
                                 "model_px": dict(nm("VAL_Px"), date=px_day(ba))})
        out["Anthropic"]["model_px"]["value"] = out["Anthropic"]["model_px"]["value"]
    # --- v0.6.22：2027 VR200 每 GW 營收校準用（Andy 2026-11-03「該校準，就去校準」）---
    # OpenAI 模型 PxQ 頁口徑一（2026 Q2 年化營收 ÷ Q2 平均上線 GW）：營收、GW（低／基準／高）、
    # 機隊每 GW 付費產能（世代加權、含生產折減）、VR200 每 GW 付費產能與生產折減。
    b = Book(dist_xlsx("openai"))
    pq = {}
    pq["gw"] = [b.num("PxQ", [(0, r"^X11$")], k) for k in (2, 3, 4)]      # 口徑一 低／基準／高
    pq["rev"] = b.num("PxQ", [(0, r"^X26$")], 3)                         # 口徑一 基準（三欄相同）
    pq["cap_fleet"] = b.num("PxQ", [(0, r"^X21$")], 3)
    pq["cap_vr200"] = b.num("PxQ", [(0, r"^X08$")], 1)
    pq["derate_vr200"] = b.num("PxQ", [(0, r"^X08$")], 4)                # 折減（採用）
    pq["year"] = b.num("PxQ", [(0, r"^X01$")], 3)
    pq["rev_c3"] = b.num("PxQ", [(0, r"^X26$")], 9)                      # 敏感度：口徑三（9 月底 run-rate）基準
    pq["gw_c3"] = b.num("PxQ", [(0, r"^X11$")], 9)
    pq["cap_fleet_handoff"] = b.num("PxQ", [(0, r"^X46$")], 3)           # 敏感度：交接檔世代組合（4.1 節）
    pq["cap_gb300"] = b.num("PxQ", [(0, r"^X07$")], 1)                   # 敏感度：VR200 產能只等於 GB300
    pq["derate_gb300"] = b.num("PxQ", [(0, r"^X07$")], 4)
    pq["hold_fleet"] = b.num("PxQ", [(0, r"^X19$")], 3)                  # 機隊每 GW 年持有成本（世代加權）
    pq["ratio_fleet"] = b.num("PxQ", [(0, r"^X29$")], 3)                 # 機隊口徑：年營收 ÷ 年算力成本（口徑一基準）
    out["OpenAI"]["pxq"] = pq
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    # v0.6.57（2026-11-21）：股票分割換算。模型每股金額仍為分割前口徑、而地圖收盤已是分割後價格時，
    # 模型的每股金額（目標價、情境價、模型現價）除以分割比例後再比較；模型改為分割後口徑（模型價日 ≥ 生效日）即自動停用。
    SPLITS = {"SNDK": (8.0, "2026-11-20")}
    for tk, (ratio, eff) in SPLITS.items():
        m = out.get(tk)
        if m and m.get("model_px", {}).get("date", "9999") < eff:
            for k in ("tp", "tp_dcf", "tp_comp", "tp_cons", "tp_comp_adj", "old_rule", "dcf_A", "dcf_C", "model_px"):
                if isinstance(m.get(k), dict) and isinstance(m[k].get("value"), (int, float)):
                    m[k]["value"] = m[k]["value"] / ratio
            for k in ("tp_cur", "tp_alt"):      # W3-3：Coord 兩讀數目標價同樣換算
                if m.get("coord"):
                    m["coord"][k]["value"] = m["coord"][k]["value"] / ratio
            m["split_adj"] = {"ratio": ratio, "effective": eff}

    # 外部稽核優化 W3-1（2026-11-23）：擷取檔寫明 tp_comp 的角色，下游不必自己推斷。
    # 有 tp_comp_adj 的模型：tp_comp＝未調整，不進加權（進加權的是 tp_comp_adj）；沒有的模型：tp_comp 直接進加權。
    # Anthropic 例外：tp_comp 取的就是調整後的值（未調整值在 tp_comp_main）。
    for tk, m in out.items():
        if isinstance(m.get("tp_comp"), dict):
            if tk == "Anthropic":
                m["tp_comp_role"] = "相對倍數調整後，進加權（未調整值見 tp_comp_main，不進加權）"
            elif "tp_comp_adj" in m:
                m["tp_comp_role"] = "未調整，不進加權（進加權的是 tp_comp_adj）"
            else:
                m["tp_comp_role"] = "直接進加權（本模型無相對倍數調整）"
    with open(OUT, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, indent=1)
    print(f"寫出 {OUT}：{len(out)} 家")


if __name__ == "__main__":
    main()
