"""Tokenomics 名稱快照（JSON）→ 一個「看起來像活頁簿」的唯讀物件，給各公司 builder/tk_link.py 用。

2026-12-13 起 Tokenomics 改以文字資料庫為事實來源（Tokenomics CLAUDE.md 修訂十二），下游不再讀它的 Excel，
改讀它發布的名稱快照：
  data/results/names_snapshot.json        現行值（文字資料庫）
  data/results/names_snapshot_v22_6.json  v22.6 基線（＝活頁簿 v22.6 的值；切換驗收用）
tk_link 原本用 openpyxl 開活頁簿，讀「具名範圍 → 儲存格」與同列 A、B、F、G 欄的標籤文字。本物件提供同樣的介面
（defined_names[名稱].attr_text、wb[頁].cell(列, 欄).value、ws["C5"].value），值全部來自快照，
所以 tk_link 的取名規則、標籤規則一行都不用改，換來源只換一行。

快照沒有的格（不是具名名稱所在的格，也不是同列 A、B、F、G 欄）一律報錯，不回傳空值：
避免下游在不知情下讀到空白。
"""
import hashlib
import json
import re
from pathlib import Path

from openpyxl.utils import column_index_from_string, get_column_letter

LIVE = "data/results/names_snapshot.json"
BASELINE = "data/results/names_snapshot_v22_6.json"
_REF = re.compile(r"^(?:'([^']+)'|([^!]+))!\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$")


class MissingCell(KeyError):
    pass


class _Name:
    def __init__(self, ref):
        self.attr_text = ref


class _Cell:
    def __init__(self, value, row=None, column=None):
        self.value = value
        self.coordinate = f"{get_column_letter(column)}{row}" if row else None


class _Sheet:
    def __init__(self, title, cells, max_row=None, max_column=None, table=False):
        self.title = title
        self._cells = cells
        self._table = table
        self.max_row = max_row or max((r for r, _ in cells), default=0)
        self.max_column = max_column or max((c for _, c in cells), default=0)
        self._rows = {r for r, c in cells if c > 2}

    def cell(self, row, column):
        key = (row, column)
        if key not in self._cells and self._table and 1 <= row <= self.max_row and 1 <= column <= self.max_column:
            # 讀表頁（快照 tables 節）：快照收錄了 A、B 欄全部、表頭列與標籤列的全部格；其餘格在活頁簿中也是空白或不讀
            if column <= 2 or row in self._rows:
                return _Cell(None, row, column)
        if key not in self._cells:
            raise MissingCell(f"Tokenomics 快照沒有 {self.title}!{get_column_letter(column)}{row}"
                              "（不是具名名稱的格，也不是同列標籤欄）")
        return _Cell(self._cells[key], row, column)

    def __getitem__(self, addr):
        m = re.fullmatch(r"([A-Z]+)(\d+)", addr)
        return self.cell(int(m.group(2)), column_index_from_string(m.group(1)))


class SnapshotWorkbook:
    def __init__(self, path):
        self.path = Path(path)
        raw = self.path.read_bytes()
        self.sha256 = hashlib.sha256(raw).hexdigest()
        snap = json.loads(raw.decode("utf-8"))
        self.source = snap["source"]
        self.mode = snap.get("textdb", {}).get("mode", "")
        self.defined_names = {}
        sheets = {}

        def put(addr, v):
            m = _REF.match(addr)
            sh = m.group(1) or m.group(2)
            sheets.setdefault(sh, {})[(int(m.group(4)), column_index_from_string(m.group(3)))] = v

        for n, it in snap["items"].items():
            if it.get("missing"):
                continue
            self.defined_names[n] = _Name(it["ref"])
            if "flatCells" in it:
                for a, v in zip(it["flatCells"], it["flat"]):
                    put(a, v)
            else:
                put(it["cell"] if "cell" in it else it["ref"], it["values"])
            m = _REF.match(it["ref"])
            sh, r1 = m.group(1) or m.group(2), int(m.group(4))
            for col, v in (it.get("rowText") or {}).items():
                sheets.setdefault(sh, {}).setdefault((r1, column_index_from_string(col)), v)
            rng = it.get("range")
            if isinstance(rng, dict) and rng.get("cells"):
                for k, a in rng["cells"].items():
                    put(a, rng[k])
        tables = snap.get("tables") or {}
        for sh, t in tables.items():
            cells = sheets.setdefault(sh, {})
            for a, v in t["cells"].items():
                m = re.fullmatch(r"([A-Z]+)(\d+)", a)
                cells[(int(m.group(2)), column_index_from_string(m.group(1)))] = v
            for n, ref in (t.get("definedNames") or {}).items():
                self.defined_names[n] = _Name(ref)
        self._sheets = {k: _Sheet(k, v, *((tables[k]["max_row"], tables[k]["max_column"], True) if k in tables else ()))
                        for k, v in sheets.items()}
        self.sheetnames = list(self._sheets)

    def __getitem__(self, sheet):
        if sheet not in self._sheets:
            raise MissingCell(f"Tokenomics 快照沒有工作表 {sheet}")
        return self._sheets[sheet]

    @property
    def label(self):
        """寫進下游 TK_Link 的來源說明：文字資料庫 @ commit（模式）。"""
        c = (self.source.get("commit") or "")[:7]
        return f"Tokenomics 文字資料庫 @ {c}（{'v22.6 基線' if self.mode == 'baseline' else '現行'}；{self.path.name}）"


def open_snapshot(tk_dir, baseline=False):
    return SnapshotWorkbook(Path(tk_dir) / (BASELINE if baseline else LIVE))
