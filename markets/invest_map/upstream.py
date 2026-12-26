"""AI 算力地圖的上游取數：每次重建都直接讀上游成品的現行版，不在本資料夾存一份占比。

讀什麼（檔名一律取 CURRENT_SNAPSHOT 指向者；沒有該檔就取 dist／data 內版號最新一份）：
  晶片內容橋接表 markets/chip_bridge/dist   每 GW 的 IT 設備拆分（VR200 2027、GB300 2026）
  Siliconomics 快照                         AI IT 資本支出、每 GW 高速 PCB、電源與液冷市場
  Wattonomics 快照                          廠房拆分
  設備模型 markets/equipment/dist           2027 設備：直接服務 AI 的部分（AI 歸屬比例低／基準／高）與全產線口徑（情境 A／B／C）
  data/inputs/refs.csv                      說明文字要用到的其他數字（份額等）→ 個股模型或快照的位置
列與欄一律用標籤找，不用儲存格位址；找不到就停止，不沿用舊值。
"""
import csv
import glob
import json
import os
import re

import openpyxl
from openpyxl.utils import column_index_from_string

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
_BOOKS = {}


def ver_key(path):
    """版號排序：v0.10 在 v0.9 之後（字串排序會排錯）；活頁簿檔名帶日期時日期優先。"""
    b = os.path.basename(path)
    m = re.search(r"_v(\d+(?:[._]\d+)*)", b)
    d = re.match(r"(\d{8})_", b)
    return (d.group(1) if d else "", tuple(int(x) for x in re.split(r"[._]", m.group(1))) if m else ())


def newest(pattern):
    fs = [f for f in glob.glob(os.path.join(ROOT, pattern)) if "trial" not in os.path.basename(f)]
    if not fs:
        raise SystemExit(f"上游成品不存在：{pattern}")
    return max(fs, key=ver_key)


def snapshot(folder, prefix):
    d = os.path.join(ROOT, folder, "data")
    cur = os.path.join(d, "CURRENT_SNAPSHOT")
    f = os.path.join(d, open(cur, encoding="utf-8").read().strip()) if os.path.exists(cur) else newest(f"{folder}/data/{prefix}_v*.json")
    return json.load(open(f, encoding="utf-8"))


def book(path):
    if path not in _BOOKS:
        _BOOKS[path] = openpyxl.load_workbook(path, data_only=True)
    return _BOOKS[path]


def find_row(ws, label, nth=1):
    k, (sect, _, last) = 0, label.rpartition(">>")      # 「段落標題>>列標籤」＝先找到段落標題，再往下找列
    inside = not sect
    for row in ws.iter_rows(min_col=1, max_col=1):
        v = str(row[0].value or "")
        if not inside:
            inside = bool(re.search(sect, v))
        elif re.search(last, v):
            k += 1
            if k == nth:
                return row[0].row
    raise SystemExit(f"{ws.title} 找不到第 {nth} 個列標籤 {label}")


def find_col(ws, row, header):
    """欄：單一字母＝欄名；其餘＝往上找第一個表頭格符合 header 的欄。"""
    if re.fullmatch(r"[A-Z]{1,2}", header):
        return column_index_from_string(header)
    for r in range(row - 1, 0, -1):
        for c in ws[r]:
            t = str(c.value or "")
            if len(t) <= 20 and re.search(header, t):          # 說明欄的長句也可能提到年份，不算表頭
                return c.column
    raise SystemExit(f"{ws.title} 第 {row} 列以上找不到欄名 {header}")


def look(path, sheet, label, header, nth=1):
    ws = book(path)[sheet]
    r = find_row(ws, label, nth)
    v = ws.cell(r, find_col(ws, r, header)).value
    if not isinstance(v, (int, float)) or isinstance(v, bool):
        raise SystemExit(f"{os.path.basename(path)} {sheet} {label}／{header} 不是數字：{v!r}")
    return float(v)


SIL = snapshot("siliconomics", "siliconomics_snapshot")
WAT = snapshot("wattonomics", "wattonomics_snapshot")
BRIDGE = newest("markets/chip_bridge/dist/*.xlsx")
EQUIP = newest("markets/equipment/dist/*.xlsx")
NAND = newest("markets/nand/dist/*.xlsx")
S = SIL["names"]
Y27 = 1            # Siliconomics 以 2026 為第一年的陣列：2027 在第 2 格（2025 起算的陣列不用這個常數）


def yr4(name, i=Y27):
    v = S[name]
    if len(v) != 4:
        raise SystemExit(f"{name} 應為 2026–2029 四個值，實際 {len(v)} 個")
    return float(v[i])


def shares(abf):
    """回傳 {'VR200': {塊: 占 IT 比例}, 'GB300': {...}} 與說明用數字。八塊互斥、合計 100%。
    abf＝ABF 載板占 IT 的 (低, 基準, 高)（輸入表，由橋接表「其他製造」切出）。
    高速 PCB：Siliconomics 的運算板＋中板從伺服器組裝殘差扣出，交換器板從網通扣出（該庫把 PCB 依用途分成這三項）。"""
    B = lambda lab, col: look(BRIDGE, "Bridge", lab, col)
    out, x = {}, {}
    for gen, col, yr in (("VR200", r"^VR200 2027 吸收", 27), ("GB300", r"^GB300$", 26)):
        it = B(r"^└ IT 設備", col)
        g = lambda lab: B(lab, col) / it
        cmp_, sw, mid = (S[f"SIF_pcb_{k}_26"] * (S[f"SIF_pcb_{k}x_27"] if yr == 27 else 1) / 1000 / it for k in ("cmp", "sw", "mid"))
        pcb = cmp_ + sw + mid
        chk = yr4("SIF_PCBperGW", yr - 26) / 1000 / it
        if abs(pcb - chk) > 1e-6:
            raise SystemExit(f"高速 PCB 三項合計 {pcb:.4%} 與 SIF_PCBperGW {chk:.4%} 不符")
        hbm, lp, nand = g(r"├ HBM$"), g(r"├ 非 HBM DRAM"), g(r"├ NAND／SSD")
        resid = g(r"└ 殘差")
        out[gen] = {
            "運算": g(r"├ GPU 晶片：NVIDIA 毛利") + g(r"├ CPU（"),
            "記憶體": hbm + lp + nand,
            "網通": g(r"^   ├ 網通") + g(r"├ SuperNIC＋DPU") - sw,
            "代工與封測": g(r"├ GPU 晶片＋CoWoS：台積電") + g(r"└ 其他製造") - abf[1],
            "載板與 PCB": abf[1] + pcb,
            "電源與散熱": g(r"├ 非 NVIDIA 機架內容"),
            "伺服器組裝": resid - cmp_ - mid,
            "儲存與管理": g(r"└ 儲存與管理"),
        }
        tot = sum(out[gen].values())
        if abs(tot - 1) > 0.002 or min(out[gen].values()) < 0:
            raise SystemExit(f"{gen} 八塊合計 {tot:.4f}（應為 1）或有負值：{out[gen]}")
        x[gen] = {"it": it, "hbm": hbm, "lpddr": lp, "nand": nand, "pcb": pcb, "abf": abf[1]}
    ws = book(BRIDGE)["In"]
    r = find_row(ws, r"^nand$")
    lo, base, hi = (float(ws.cell(r, find_col(ws, r, h)).value) for h in (r"^VR200 低", r"^VR200 基準", r"^VR200 高"))
    x["nand_lo"], x["nand_base"], x["nand_hi"] = lo, base, hi          # US$M／架
    v = x["VR200"]
    x["mem_lo"] = out["VR200"]["記憶體"] - v["nand"] * (1 - lo / base)     # 機架售價不變，NAND 少掉的部分回到伺服器組裝殘差
    r = find_row(ws, r"^hbm_p27$")
    x["hbm_p"] = float(ws.cell(r, find_col(ws, r, r"^VR200 基準")).value)
    return out, x


def equipment():
    """設備 ÷ AI IT 資本支出（Siliconomics SIF_AIITCapex_Base 2027），兩種口徑：
    ai   ＝情境 B 各段設備 × 該模型自己的 AI 歸屬比例（In 頁 ai_*，低／基準／高）→ 價值鏈級距用這個
    share＝先進邏輯＋DRAM＋先進封裝產線全部算入（模型的「AI 相關設備」，情境 A／B／C）→ 只並列"""
    it = yr4("SIF_AIITCapex_Base")
    ws = book(EQUIP)["Mkt"]
    out, scen = {}, None
    for row in ws.iter_rows(min_row=1, max_row=40):
        a = str(row[0].value or "")
        m = re.match(r"\s*情境 ([ABC])", a)
        if m:
            scen = m.group(1)
        if re.match(r"\s*AI 相關設備$", a) and scen and scen not in out:
            out[scen] = float(ws.cell(row[0].row, find_col(ws, row[0].row, r"2027")).value)
    if set(out) != {"A", "B", "C"}:
        raise SystemExit(f"設備模型 Mkt 摘要找不到三情境 AI 相關設備：{out}")
    c27 = find_col(ws, 5, r"^2027$")            # 欄名只認頁首那一列：下方「見頂年度」列的值也會是 2027
    M = lambda lab: float(ws.cell(find_row(ws, lab), c27).value)
    if abs(M(r"^5B\.>>^先進邏輯") + M(r"^5B\.>>^DRAM（含 HBM）") + M(r"^5B\.>>^先進封裝") - out["B"]) > 1e-6:
        raise SystemExit("設備模型情境 B 各段合計 ≠ AI 相關設備")
    seg = {"ai_lg": M(r"^台積電設備（B；"), "ai_hb": M(r"^5B\.>>^DRAM（含 HBM）"), "ai_pk": M(r"^5B\.>>^先進封裝"), "ai_ts": M(r"^5B\.>>^測試與其他封裝")}
    ai = {h: sum(v * look(EQUIP, "In", f"^{k}$", f"^{h}$") for k, v in seg.items()) for h in ("低", "基準", "高")}
    if not 0 < ai["低"] <= ai["基準"] <= ai["高"] <= out["C"]:
        raise SystemExit(f"設備 AI 歸屬金額不合理：{ai}，全產線 {out}")
    return {"it": it, "usd": out, "share": {k: v / it for k, v in out.items()}, "ai_usd": ai, "ai": {k: v / it for k, v in ai.items()}}


def facility():
    n = WAT["names"]
    p = {k: float(n[f"WIF_Facility_{k}_2027"]) for k in ("dist", "ups", "cool", "gen", "bldg", "labor", "land", "net", "prof", "resid")}
    p["tot"] = sum(p.values())
    p["pc"] = p["dist"] + p["ups"] + p["cool"] + p["gen"]
    return p


def refs(path=os.path.join(HERE, "data", "inputs", "refs.csv")):
    """refs.csv：key, kind, where, label, header, nth, 說明。kind＝sif（Siliconomics 名稱）／model（個股資料夾）／nand。"""
    out = {}
    with open(path, encoding="utf-8", newline="") as f:
        for r in csv.DictReader(f):
            if r["key"] in out:
                raise SystemExit(f"refs.csv 鍵重複：{r['key']}")
            if r["kind"] == "sif":
                v = S[r["where"]]
                out[r["key"]] = float(v[int(r["nth"])] if isinstance(v, list) else v)
            else:
                folder, sheet = r["where"].split("/")
                p = NAND if r["kind"] == "nand" else newest(f"{folder}/dist/*.xlsx")
                out[r["key"]] = look(p, sheet, r["label"], r["header"], int(r["nth"] or 1))
    return out


def render(text, vals):
    """把說明文字的 {名稱:格式} 換成上游現值；沒有的名稱直接報錯。"""
    try:
        return text.format_map(vals)
    except KeyError as e:
        raise SystemExit(f"說明文字用到沒有定義的數字 {e}：{text}")


def grade(x):
    """價值鏈分數級距：相當於 IT 設備支出的 ≥20% 100、10–20% 75、5–10% 50、<5% 25（與活頁簿公式相同）。"""
    return 100 if x >= 0.2 else 75 if x >= 0.1 else 50 if x >= 0.05 else 25
