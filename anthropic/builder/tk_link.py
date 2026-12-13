"""Tokenomics 快照讀取（沿用 OpenAI v0.6 的 63 名；Anthropic A2 加讀 NonNV 表，規格 D6）。

- 值取自 Tokenomics 來源（v0.2.6 起預設＝文字資料庫名稱快照 data/results/names_snapshot.json；source="xlsx" 為舊做法，讀 model/CURRENT 活頁簿），逐名讀出寫入 TK_Link；不用 Excel 外部連結。
- 列序：P1 原 37 名（列位不變）→ SRC_DEM_010–013（＋013 低／高）→ Block 6（IF_Alloc* 7 名）→ S1 新增（r6 下游需要）→ S4 新增（IF_CapexTotal）。
- 工作單要求、但 Tokenomics 現行版沒有的名稱：逐名列入、值留空、狀態 PENDING_NOTE（E1；check_tk_snapshot 報 MISSING）。
"""
from __future__ import annotations

import hashlib
import re
import subprocess
import sys
from pathlib import Path

import openpyxl

# 工作單 P1-3 的名稱樣式（依序）
PATTERNS = [
    r"IF_TokGW_(Luna|Sol|Astra)", r"IF_Util", r"IF_HoldEcon", r"IF_FullCost_(Luna|Sol|Astra)",
    r"IF_Price(Fresh|Cached|Think|Out|Ref)_(Luna|Sol|Astra)", r"IF_FrontRef_(Luna|Sol|Astra)",
    r"IF_ProgGWyr_(Luna|Sol|Astra)", r"IF_RDMult", r"IF_TrainGenDefault",
]
SRC_DEM = [f"SRC_DEM_{i:03d}" for i in range(4, 14)] + ["SRC_DEM_013_Lo", "SRC_DEM_013_Hi"]   # 013 只有低／高（無點值）
# Block 6（v5.15 起）：工作單暫定名與 Tokenomics 實際名稱相同；IF_AllocQ1_R2 為 r2 補列
BLOCK6 = ["IF_AllocQ1", "IF_AllocQ1_R2", "IF_AllocQ2", "IF_AllocServeGW", "IF_AllocRDGW", "IF_AllocDemand", "IF_AllocImpliedNk"]
# S1 新增（工程類；r6 下游會用到）：訓練成本（P3 研發檢查）、每 GW 理論營收（P4 命題對照）、
# 全成本下游預設（Tokenomics 標為「下游預設」；P4 對照）、L1 問 3 研發算力成本（P4 Q3，r6 P4-2）
EXTRA_PATTERNS = [
    r"IF_TrainCost_(Luna|Sol|Astra)", r"IF_RevGW_(Luna|Sol|Astra)", r"IF_FullCostDefault_(Luna|Sol|Astra)",
]
EXTRA_NAMES = ["L1_Ans3", "L1_Ans3_Lo", "L1_Ans3_Hi"]
# S4 新增（工程類；P4 自建 GW 需要每 GW 資本支出；列於最後，既有列位不變）
S4_NAMES = ["IF_CapexTotal"]
# Anthropic A2 新增（工程類；任務類別每任務 token 取自 Tokenomics，不在本模型自設）：任務名稱、任務長度、每次嘗試新鮮／快取／decode token
A2_NAMES = ["IF_HdrTask", "IF_TaskLen", "IF_TaskTokFresh", "IF_TaskTokCached", "IF_TaskTokDec"]
# v0.1.2（Tokenomics v18.0 新增；只作對照，不回饋計算）：VR200 每 GW 營收 P × Q（第一年、FY2026 口徑、壽命期年均）、付費 token 實際產出 Q、token 帳未閉合倍數、收入面 m 主口徑
V18_NAMES = [f"L1_RevGW_PQ_VR200{s}{b}" for s in ("", "_FY", "_Life") for b in ("", "_Lo", "_Hi")] + \
            [f"L1_TokGW_PaidPQ_VR200{b}" for b in ("", "_Lo", "_Hi")] + ["L1_TokLedger_2026Q2", "L1_M"]
# v0.1.3 B（η 診斷；只對照，不回饋計算）：TK 實際利用率、VR200 每 GW 付費產能（TK 參考層級組合）、落差分解 L1_Gap*（OpenAI 口徑）
V19B_NAMES = ["IF_UtilActual", "IF_UtilActual_Lo", "IF_UtilActual_Hi", "L1_TokGW_PaidCap_VR200", "B4_MixPaid"] + \
             [f"L1_Gap{g}{b}" for g in ("Prompt", "SpendBasis", "ISL", "Util", "Product", "Unexplained") for b in ("", "_Lo", "_Hi")]
# v0.1.4（η 診斷補充；只對照，不回饋計算）：TK 生產折減（Interface 具名範圍；v19.0 起）。列在 V19B 之後（新列加在尾端）
V19B_NAMES += ["IF_ProdDerate"]
# v0.1.7（工作單 W2：自建資本支出 GW 法，廠房依 lag 提前入帳，與 Wattonomics Gap 頁同一套）：每 GW 資本支出拆 IT 與廠房（Interface 具名範圍）；列在最後（新列加在尾端）
V17_NAMES = ["IF_CapexIT", "IF_CapexFacility"]
# v0.2.6：EtaDiag f_W 補第 4 層（Terra）需要 IF_TokGW_Terra；Tokenomics 名稱快照（a5be5ee）尚未收錄（活頁簿 v22.6 有）→ 列為待提供（Tokenomics 缺口），快照收錄後自動取值
V17_NAMES += ["IF_TokGW_Terra"]
PENDING_NOTE = "待 Tokenomics 提供"


def _split(attr: str):
    m = re.match(r"^(?:'([^']+)'|([^!]+))!\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$", attr)
    sheet = m.group(1) or m.group(2)
    return sheet, m.group(3), int(m.group(4)), m.group(5), (int(m.group(6)) if m.group(6) else None)


TK_SOURCES = ("snapshot", "snapshot-baseline", "xlsx")


_TK_CACHE: dict = {}


def _open_tk(tk_dir: Path, source: str):
    """同一個 (tk_dir, source) 只開一次（read_snapshot 與 read_nonnv 共用）。"""
    key = (str(Path(tk_dir).resolve()), source)
    if key not in _TK_CACHE:
        _TK_CACHE[key] = _open_tk_raw(tk_dir, source)
    return _TK_CACHE[key]


def _open_tk_raw(tk_dir: Path, source: str):
    """回傳 (wb, path, current, version, sha)。source：snapshot＝Tokenomics 名稱快照 data/results/names_snapshot.json（文字資料庫現行值；v0.2.6 起預設）；
    snapshot-baseline＝names_snapshot_v22_6.json（v22.6 基線，切換驗收用）；xlsx＝舊做法，讀 model/CURRENT 的活頁簿。
    快照以 tools/tokenomics/snapshot_workbook.py 包成與活頁簿相同的介面（含讀表頁），下面的取名與標籤規則不變。"""
    tk_dir = Path(tk_dir)
    sha = subprocess.run(["git", "-C", str(tk_dir), "rev-parse", "HEAD"], capture_output=True, text=True).stdout.strip()
    if source == "xlsx":
        current = (tk_dir / "model" / "CURRENT").read_text(encoding="utf-8").strip()
        path = tk_dir / "model" / current
        m = re.search(r"_v(\d+(?:\.\d+)?)\.xlsx$", current)
        wb = openpyxl.load_workbook(path, data_only=True)
        version = f"v{m.group(1)}" if m else "?"
    elif source in ("snapshot", "snapshot-baseline"):
        sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "tools" / "tokenomics"))
        from snapshot_workbook import open_snapshot
        wb = open_snapshot(tk_dir, baseline=(source == "snapshot-baseline"))
        path, current = wb.path, wb.path.name
        gen7 = (wb.source.get("commit") or "")[:7]        # 快照內記錄的產生提交（source.commit）；sha＝checkout 的 HEAD
        dirty = subprocess.run(["git", "-C", str(tk_dir), "status", "--porcelain", "--untracked-files=no"], capture_output=True, text=True).stdout.strip()
        if not sha or not gen7 or dirty:
            raise SystemExit(f"中止：Tokenomics checkout 的 HEAD（{sha[:7] or '空'}）、快照產生提交（{gen7 or '空'}）必須都有值，且工作樹不得有未提交的改動（{dirty[:80] or '無'}）")
        current = f"{current}（快照產生提交 {gen7}）"
        version = f"textdb@{sha[:7]}" + ("（v22.6 基線）" if source == "snapshot-baseline" else "")
    else:
        raise SystemExit(f"--tk-source 必須是 {TK_SOURCES}")
    return wb, path, current, version, sha


def read_snapshot(tk_dir: Path, source: str = "snapshot"):
    wb, path, current, version, sha = _open_tk(tk_dir, source)
    sha256 = hashlib.sha256(path.read_bytes()).hexdigest()
    names = {k: v.attr_text for k, v in wb.defined_names.items()}
    chosen = []
    for pat in PATTERNS:
        chosen += sorted(n for n in names if re.fullmatch(pat, n))
    chosen += [n for n in SRC_DEM if n in names]
    chosen += [n for n in BLOCK6 if n in names]
    for pat in EXTRA_PATTERNS:
        chosen += sorted(n for n in names if re.fullmatch(pat, n))
    chosen += [n for n in EXTRA_NAMES if n in names]
    chosen += [n for n in S4_NAMES if n in names]
    chosen += [n for n in A2_NAMES if n in names]
    chosen += [n for n in V18_NAMES if n in names]
    chosen += [n for n in V19B_NAMES if n in names]
    chosen += [n for n in V17_NAMES if n in names]
    rows, seen = [], set()
    for n in chosen:
        if n in seen:
            continue
        seen.add(n)
        sheet, c1, r1, c2, r2 = _split(names[n])
        ws = wb[sheet]
        if c2:
            from openpyxl.utils import column_index_from_string as ci
            vals = [ws.cell(r1, k).value for k in range(ci(c1), ci(c2) + 1)]
        else:
            vals = [ws[f"{c1}{r1}"].value]
        if sheet == "Interface":
            label = re.sub(r"[\s　]*\[IF_[^\]]*\]\s*$", "", str(ws.cell(r1, 1).value))
            unit = ws.cell(r1, 2).value or ""
        elif sheet == "L1":
            col = {"D": "基準", "E": "低", "F": "高"}.get(c1, c1)
            label = f"{ws.cell(r1, 2).value}（{col}）"
            unit = ws.cell(r1, 7).value or ""
        elif sheet == "Cap_In":          # 讀表頁（快照 tables 節）：A 欄標籤、B 欄單位（F 欄是第 4 格數值，不是單位）
            label = str(ws.cell(r1, 1).value)
            unit = ws.cell(r1, 2).value or ""
        else:
            label = f"{ws.cell(r1, 2).value}（{ws.cell(r1, 7).value}）"
            unit = ws.cell(r1, 6).value or ""
        rows.append(dict(name=n, kind=n.split("_")[0], label=label, unit=unit, values=vals, status="OK"))
    present = {r["name"] for r in rows}
    # 工作單要求、但 Tokenomics 現行版沒有者：逐名列入、值留空（E1）
    wanted = SRC_DEM + BLOCK6 + EXTRA_NAMES + S4_NAMES + A2_NAMES + V18_NAMES + V19B_NAMES + V17_NAMES
    pending = [dict(name=n, kind=n.split("_")[0], label="", unit="", values=[], status=PENDING_NOTE) for n in wanted if n not in present]
    hdr_gen = [wb["Interface"].cell(4, k).value for k in range(3, 18)]
    hdr_cost = [wb["Interface"].cell(5, k).value for k in range(3, 18)]
    return dict(file=current, version=version, sha=sha, sha256=sha256, rows=rows, pending=pending,
                hdr_gen=hdr_gen, hdr_cost=hdr_cost)


# ── Anthropic A2（規格 D6、D6 r1）：NonNV 表不是具名範圍，以列標籤＋欄標題讀表 ──
NONNV_SHEET = "NonNV"
NONNV_FAMILIES = [("TPUv7", "Google TPU v7 Ironwood"), ("Trn3", "AWS Trainium3"), ("MI455X", "AMD MI455X（Helios）")]
NONNV_COLS = [("Out", "產出比 基準"), ("OutLo", "產出比 低"), ("OutHi", "產出比 高"),
              ("Hold", "持有比 基準"), ("HoldLo", "持有比 低"), ("HoldHi", "持有比 高")]
NONNV_STATUS = "讀表（非具名）"


# 讀表的頁與標題列（A3 起加 Tokenomics Inputs 頁的 PUE 列：Tokenomics 未設具名範圍；工作單 A3「PUE：TK 若有則改引用」）
TABLE_HDR_ROW = {"NonNV": 4, "Inputs": 3}
TABLE_ROWS = [("Inputs", "PUE", [("TK_PUE", "基準"), ("TK_PUE_Lo", "低成本"), ("TK_PUE_Hi", "高成本")], "x（設施電力 ÷ IT 電力）")]


def table_lookup(wb, sheet: str, label: str, hdr: str):
    """在 sheet 頁找 A 欄＝label 的列、標題列（TABLE_HDR_ROW）＝hdr 的欄；回傳 (值, 儲存格位址)；找不到回傳 (None, None)。"""
    if sheet not in wb.sheetnames:
        return None, None
    ws = wb[sheet]
    h = TABLE_HDR_ROW.get(sheet, 4)
    col = next((c for c in range(1, ws.max_column + 1) if ws.cell(h, c).value == hdr), None)
    row = next((r for r in range(h + 1, ws.max_row + 1) if ws.cell(r, 1).value == label), None)
    if col is None or row is None:
        return None, None
    return ws.cell(row, col).value, ws.cell(row, col).coordinate


def nonnv_lookup(wb, label: str, hdr: str):
    """在 NonNV 頁找 A 欄＝label 的列、第 4 列標題＝hdr 的欄；回傳 (值, 儲存格位址)；找不到回傳 (None, None)。"""
    return table_lookup(wb, NONNV_SHEET, label, hdr)


def read_nonnv(tk_dir: Path, source: str = "snapshot"):
    wb = _open_tk(tk_dir, source)[0]
    rows = []
    for fam, label in NONNV_FAMILIES:
        for suf, hdr in NONNV_COLS:
            v, addr = nonnv_lookup(wb, label, hdr)
            if v is None:
                raise RuntimeError(f"Tokenomics NonNV 找不到：{label}／{hdr}")
            rows.append(dict(name=f"{NONNV_SHEET}!{label}!{hdr}", our=f"TK_NNV_{fam}_{suf}", label=f"{label}：{hdr}（相對 VR200；NonNV!{addr}）",
                             unit="倍", values=[v], status=NONNV_STATUS))
    for sheet, label, cols, unit in TABLE_ROWS:          # A3：PUE（Tokenomics Inputs 頁，非具名）
        for our, hdr in cols:
            v, addr = table_lookup(wb, sheet, label, hdr)
            if v is None:
                raise RuntimeError(f"Tokenomics {sheet} 找不到：{label}／{hdr}")
            rows.append(dict(name=f"{sheet}!{label}!{hdr}", our=our, label=f"{label}：{hdr}（Tokenomics {sheet}!{addr}；非具名）",
                             unit=unit, values=[v], status=NONNV_STATUS))
    return rows
