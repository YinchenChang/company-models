"""Tokenomics 快照讀取（工作單 P1-3；補充 1 第 1 點；S1＝v0.6-P1.1）。

- 值依 source 取自 Tokenomics 名稱快照（data/results/names_snapshot.json；v0.6.8 起預設）、v22.6 基線快照或 model/CURRENT 活頁簿（xlsx），逐名讀出寫入 TK_Link；不用 Excel 外部連結。
- 列序：P1 原 37 名（列位不變）→ SRC_DEM_010–013（＋013 低／高）→ Block 6（IF_Alloc* 7 名）→ S1 新增（r6 下游需要）→ S4 新增（IF_CapexTotal）。
- 工作單要求、但 Tokenomics 現行版沒有的名稱：逐名列入、值留空、狀態 PENDING_NOTE（E1；check_tk_snapshot 報 MISSING）。
"""
from __future__ import annotations

import hashlib
import re
import sys
import subprocess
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
PENDING_NOTE = "待 Tokenomics 提供"


# ── v0.6.1 P×Q 取數名稱（v0.6.2 起併入 TK_Link，單一 v19.0 快照；原 TKQ_ 前綴退役）──
# 只取 Interface 的 P×Q 取數名稱與 SRC_Demand 的五個公司層級原始數據；不得連 B4_／AL_／L1_／CTL_（Tokenomics README）。
PXQ_NAMES = (
    ["IF_HoldEcon", "IF_TokGWPaidMix", "IF_Disc", "IF_ProdDerate", "IF_FleetProdRatio_VR200", "IF_PxEffMix", "IF_PxEffMix_Lo", "IF_PxEffMix_Hi",
     "IF_PxEffMix25", "IF_PxEffMix25_Lo", "IF_PxEffMix25_Hi", "IF_ServeShare", "IF_FreeShare",
     "IF_MixPaid_Luna", "IF_MixPaid_Sol", "IF_MixPaid_Astra"]
    + [f"IF_UtilActual{s}" for s in ("", "_Lo", "_Hi")]
    + [f"IF_LTotalDisc{s}" for s in ("", "_Lo", "_Hi")]
    + [f"IF_LTotalFleetVDisc{s}" for s in ("", "_Lo", "_Hi")]
    + ["SRC_DEM_004", "SRC_DEM_006", "SRC_DEM_007", "SRC_DEM_008", "SRC_DEM_009"]
)
PXQ_FORBIDDEN = ("B4_", "AL_", "L1_", "CTL_")


# v0.6.2 新增（工程類）：研發算力占比 Q1 的區間端點與時效旗標（v13.0 起 IF_AllocQ1 視為區間；使用前確認 RNG_StaleFlag＝『一致』）
RNG_NAMES = ["RNG_IF_AllocQ1_Lo", "RNG_IF_AllocQ1_Hi", "RNG_StaleFlag"]
V062_NAMES = [n for n in PXQ_NAMES] + RNG_NAMES


def _split(attr: str):
    m = re.match(r"^(?:'([^']+)'|([^!]+))!\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$", attr)
    sheet = m.group(1) or m.group(2)
    return sheet, m.group(3), int(m.group(4)), m.group(5), (int(m.group(6)) if m.group(6) else None)


TK_SOURCES = ("snapshot", "snapshot-baseline", "xlsx")


def read_snapshot(tk_dir: Path, source: str = "snapshot"):
    """source：snapshot＝Tokenomics 名稱快照 data/results/names_snapshot.json（文字資料庫現行值；2026-12-13 起預設）；
    snapshot-baseline＝names_snapshot_v22_6.json（v22.6 基線，切換驗收用）；xlsx＝舊做法，讀 model/CURRENT 的活頁簿。
    快照以 tools/tokenomics/snapshot_workbook.py 包成與活頁簿相同的介面，下面的取名與標籤規則不變。"""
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
    chosen += [n for n in V062_NAMES if n in names]           # v0.6.2：P×Q 名稱與 RNG 併入（已在前面者不重複）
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
        if n.startswith("RNG_"):
            label = f"{ws.cell(r1, 1).value} {ws.cell(r1, 2).value or ''}".strip()
            unit = "%" if n.endswith(("_Lo", "_Hi")) else "文字"
        elif sheet == "Interface":
            label = re.sub(r"[\s　]*\[IF_[^\]]*\]\s*$", "", str(ws.cell(r1, 1).value))
            unit = ws.cell(r1, 2).value or ""
        elif sheet == "L1":
            col = {"D": "基準", "E": "低", "F": "高"}.get(c1, c1)
            label = f"{ws.cell(r1, 2).value}（{col}）"
            unit = ws.cell(r1, 7).value or ""
        else:
            label = f"{ws.cell(r1, 2).value}（{ws.cell(r1, 7).value}）"
            unit = ws.cell(r1, 6).value or ""
        rows.append(dict(name=n, kind=n.split("_")[0], label=label, unit=unit, values=vals, status="OK"))
    present = {r["name"] for r in rows}
    # 工作單要求、但 Tokenomics 現行版沒有者：逐名列入、值留空（E1）
    wanted = SRC_DEM + BLOCK6 + EXTRA_NAMES + S4_NAMES + V062_NAMES
    pending = [dict(name=n, kind=n.split("_")[0], label="", unit="", values=[], status=PENDING_NOTE) for n in wanted if n not in present]
    hdr_gen = [wb["Interface"].cell(4, k).value for k in range(3, 18)]
    hdr_cost = [wb["Interface"].cell(5, k).value for k in range(3, 18)]
    return dict(file=current, version=version, sha=sha, rows=rows, pending=pending, source=source,
                hdr_gen=hdr_gen, hdr_cost=hdr_cost, gen_commit=(wb.source.get("commit") or "") if source != "xlsx" else "", file_sha256=hashlib.sha256(path.read_bytes()).hexdigest())


