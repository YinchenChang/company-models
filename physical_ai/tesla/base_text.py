# -*- coding: utf-8 -*-
"""Tesla 原檔引擎（post-3Q26 季度引擎等 10 張工作表）的文字版：匯出與讀回（2026-12-19）。

依據：規則檔《範圍_AI供應鏈》第 28 條：資料以 CSV 儲存、計算由程式執行，Excel 只是成品。
build_tesla.py 原本以 data/base_post3Q26.xlsx（原檔的可公開版）為底稿改版；現在底稿改存成 data/base/ 下的文字檔，
建置時由本模組在記憶體裡組回活頁簿，不再讀任何 xlsx 底稿。

data/base/ 的檔案（全部 UTF-8）：
  inputs.csv    原檔的常數格：sheet, cell, value（數字或文字；寫法見 tools/textdb/rows_csv.py：像數字的文字前加 '）
  formulas.csv  原檔的公式格：sheet, cell, formula, cached（cached＝原檔存下的值，只供對照與「原檔參照失效」偵測，不參與計算）
  format.csv    每格的格式：sheet, cell, style（styles.csv 的編號）
  styles.csv    格式表：style, number_format, font, fill, border, alignment, protection（後五欄是 Excel 的格式 XML 片段）
  sheets.csv    工作表：順序、顯示狀態、凍結窗格、預設欄寬、欄寬與列高（JSON）
  extras.csv    其他：註解、超連結、表格（Excel table）、文件屬性
  theme.xml     佈景主題（顏色與字型的對照表；只影響顯示）
用法：
  python3 physical_ai/tesla/base_text.py export <底稿.xlsx> [輸出資料夾，預設 data/base]   （搬家時用一次）
  python3 physical_ai/tesla/base_text.py check <底稿.xlsx>                               （讀回後與該 xlsx 逐格比對；搬家驗收用。原 data/base_post3Q26.xlsx 已刪除，git 歷史可取回）
"""
import csv
import json
import os
import sys

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, Protection
from openpyxl.styles.fills import Fill
from openpyxl.worksheet.table import Table
from openpyxl.xml.functions import fromstring, tostring

HERE = os.path.dirname(os.path.abspath(__file__))
DIR = os.path.join(HERE, "data", "base")
sys.path.append(os.path.join(HERE, "..", "..", "tools", "textdb"))
import rows_csv  # noqa: E402

COLW_ATTRS = ("width", "hidden", "outlineLevel", "bestFit", "collapsed")
ROWH_ATTRS = ("height", "hidden", "outlineLevel", "collapsed")


def _x(obj):
    return tostring(obj.to_tree()).decode("utf-8")


def _w(path, head, rows):
    with open(path, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh, lineterminator="\n")
        w.writerow(head)
        w.writerows(rows)


def _r(path):
    with open(path, newline="", encoding="utf-8") as fh:
        rd = csv.reader(fh)
        next(rd)
        return list(rd)


def export(xlsx, out=DIR):
    os.makedirs(out, exist_ok=True)
    wb = openpyxl.load_workbook(xlsx)
    wv = openpyxl.load_workbook(xlsx, data_only=True)
    inputs, formulas, fmt, extras, sheets = [], [], [], [], []
    styles, sid = [], {}
    for ws in wb.worksheets:
        vs = wv[ws.title]
        for row in ws.iter_rows():
            for c in row:
                if c.value is not None:
                    if c.data_type == "f":
                        if not isinstance(c.value, str):
                            raise SystemExit(f"{ws.title}!{c.coordinate}：不支援的公式型別 {type(c.value).__name__}")
                        formulas.append([ws.title, c.coordinate, c.value, rows_csv.enc(vs[c.coordinate].value)])
                    else:
                        if c.data_type not in ("n", "s"):
                            raise SystemExit(f"{ws.title}!{c.coordinate}：不支援的資料型別 {c.data_type}")
                        inputs.append([ws.title, c.coordinate, rows_csv.enc(c.value)])
                if c.has_style:
                    key = (c.number_format, _x(c.font), _x(c.fill), _x(c.border), _x(c.alignment), _x(c.protection))
                    if key not in sid:
                        sid[key] = len(styles) + 1
                        styles.append([sid[key], *key])
                    fmt.append([ws.title, c.coordinate, sid[key]])
                if c.comment:
                    extras.append([ws.title, c.coordinate, "comment", json.dumps(
                        {"text": c.comment.text, "author": c.comment.author, "width": c.comment.width, "height": c.comment.height}, ensure_ascii=False)])
                if c.hyperlink:
                    h = c.hyperlink
                    extras.append([ws.title, c.coordinate, "hyperlink", json.dumps(
                        {"target": h.target, "location": h.location, "tooltip": h.tooltip, "display": h.display}, ensure_ascii=False)])
        for t in ws.tables.values():
            extras.append([ws.title, t.ref, "table", _x(t)])
        cw = {k: {a: getattr(d, a) for a in COLW_ATTRS} | {"min": d.min, "max": d.max} for k, d in ws.column_dimensions.items()}
        rh = {str(k): {a: getattr(d, a) for a in ROWH_ATTRS} for k, d in ws.row_dimensions.items()
              if any(getattr(d, a) for a in ROWH_ATTRS)}
        sheets.append([ws.title, ws.sheet_state, ws.freeze_panes or "", rows_csv.enc(ws.sheet_format.defaultColWidth),
                       rows_csv.enc(ws.sheet_format.defaultRowHeight), json.dumps(cw, ensure_ascii=False), json.dumps(rh, ensure_ascii=False)])
    for attr in ("creator", "lastModifiedBy", "title", "subject", "description", "keywords", "category"):
        v = getattr(wb.properties, attr)
        if v:
            extras.append(["", "", "property", json.dumps({attr: v}, ensure_ascii=False)])
    extras.append(["", "", "active", json.dumps({"index": wb.index(wb.active)})])
    extras.append(["", "", "default_font", _x(wb._fonts[0])])      # 沒有個別格式的格用的字型（原檔是 Calibri charset 1）
    _w(os.path.join(out, "inputs.csv"), ["sheet", "cell", "value"], inputs)
    _w(os.path.join(out, "formulas.csv"), ["sheet", "cell", "formula", "cached"], formulas)
    _w(os.path.join(out, "format.csv"), ["sheet", "cell", "style"], fmt)
    _w(os.path.join(out, "styles.csv"), ["style", "number_format", "font", "fill", "border", "alignment", "protection"], styles)
    _w(os.path.join(out, "sheets.csv"), ["sheet", "state", "freeze", "default_col_width", "default_row_height", "col_widths", "row_heights"], sheets)
    _w(os.path.join(out, "extras.csv"), ["sheet", "cell", "kind", "data"], extras)
    if wb.loaded_theme:
        open(os.path.join(out, "theme.xml"), "wb").write(wb.loaded_theme)
    print(f"匯出：常數 {len(inputs)} 格、公式 {len(formulas)} 格、格式 {len(styles)} 種、工作表 {len(sheets)} 張、其他 {len(extras)} 項 → {out}")


def _fill(xml):
    return Fill.from_tree(fromstring(xml))


def load(src=DIR):
    """回傳 (活頁簿, 原檔存下的值 {(sheet, cell): 值})。活頁簿與用 openpyxl 開原檔得到的內容相同（公式、常數、格式、註解）。"""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for sh, cell, kind, data in _r(os.path.join(src, "extras.csv")):
        if kind == "default_font":
            from openpyxl.utils.indexed_list import IndexedList
            wb._fonts = IndexedList([Font.from_tree(fromstring(data))])
    for name, state, freeze, dcw, drh, cw, rh in _r(os.path.join(src, "sheets.csv")):
        ws = wb.create_sheet(name)
        ws.sheet_state = state
        if freeze:
            ws.freeze_panes = freeze
        ws.sheet_format.defaultColWidth = rows_csv.dec(dcw)
        if rows_csv.dec(drh) is not None:
            ws.sheet_format.defaultRowHeight = rows_csv.dec(drh)
        for k, d in json.loads(cw).items():
            cd = ws.column_dimensions[k]
            cd.min, cd.max = d["min"], d["max"]
            for a in COLW_ATTRS:
                setattr(cd, a, d[a])
        for k, d in json.loads(rh).items():
            rd = ws.row_dimensions[int(k)]
            for a in ROWH_ATTRS:
                setattr(rd, a, d[a])
    for sh, cell, v in _r(os.path.join(src, "inputs.csv")):
        wb[sh][cell].value = rows_csv.dec(v)
    cached = {}
    for sh, cell, f, cv in _r(os.path.join(src, "formulas.csv")):
        wb[sh][cell].value = f
        cached[(sh, cell)] = rows_csv.dec(cv)
    st = {}
    for sid, nf, font, fill, border, align, prot in _r(os.path.join(src, "styles.csv")):
        st[sid] = (nf, Font.from_tree(fromstring(font)), _fill(fill), Border.from_tree(fromstring(border)),
                   Alignment.from_tree(fromstring(align)), Protection.from_tree(fromstring(prot)))
    for sh, cell, sid in _r(os.path.join(src, "format.csv")):
        c = wb[sh][cell]
        nf, font, fill, border, align, prot = st[sid]
        c.number_format, c.font, c.fill, c.border, c.alignment, c.protection = nf, font, fill, border, align, prot
    for sh, cell, kind, data in _r(os.path.join(src, "extras.csv")):
        if kind == "comment":
            d = json.loads(data)
            cm = Comment(d["text"], d["author"])
            cm.width, cm.height = d["width"], d["height"]
            wb[sh][cell].comment = cm
        elif kind == "hyperlink":
            d = json.loads(data)
            c = wb[sh][cell]
            c.hyperlink = d["target"] or None
            if c.hyperlink is None and d["location"]:
                from openpyxl.worksheet.hyperlink import Hyperlink
                c.hyperlink = Hyperlink(ref=cell, location=d["location"])
            if c.hyperlink is not None:
                c.hyperlink.location, c.hyperlink.tooltip, c.hyperlink.display = d["location"], d["tooltip"], d["display"]
        elif kind == "table":
            wb[sh].add_table(Table.from_tree(fromstring(data)))
        elif kind == "property":
            for a, v in json.loads(data).items():
                setattr(wb.properties, a, v)
        elif kind == "active":
            wb.active = json.loads(data)["index"]
    tp = os.path.join(src, "theme.xml")
    if os.path.exists(tp):
        wb.loaded_theme = open(tp, "rb").read()
    return wb, cached


def compare(a, b, va=None):
    """逐格比較兩本活頁簿（openpyxl 物件）：值或公式、格式、註解、超連結、欄寬列高、工作表設定。回傳差異清單。"""
    d = []
    if a.sheetnames != b.sheetnames:
        d.append(("sheets", a.sheetnames, b.sheetnames))
    for s in a.sheetnames:
        A, B = a[s], b[s]
        if (A.sheet_state, A.freeze_panes) != (B.sheet_state, B.freeze_panes):
            d.append((s, "sheet", (A.sheet_state, A.freeze_panes), (B.sheet_state, B.freeze_panes)))
        for k, x in A.column_dimensions.items():
            y = B.column_dimensions[k]
            if any(getattr(x, t) != getattr(y, t) for t in COLW_ATTRS + ("min", "max")):
                d.append((s, "col", k))
        for k, x in A.row_dimensions.items():
            y = B.row_dimensions[k]
            if any(getattr(x, t) != getattr(y, t) for t in ROWH_ATTRS):
                d.append((s, "row", k))
        if sorted(A.tables) != sorted(B.tables):
            d.append((s, "tables"))
        R, C = max(A.max_row, B.max_row), max(A.max_column, B.max_column)
        for r in range(1, R + 1):
            for c in range(1, C + 1):
                x, y = A.cell(r, c), B.cell(r, c)
                if x.value != y.value or type(x.value) is not type(y.value):
                    d.append((s, x.coordinate, "value", x.value, y.value))
                if x.number_format != y.number_format or any(_x(getattr(x, t)) != _x(getattr(y, t)) for t in ("font", "fill", "border", "alignment", "protection")):
                    d.append((s, x.coordinate, "style"))
                cx, cy = x.comment, y.comment
                if (cx and (cx.text, cx.author)) != (cy and (cy.text, cy.author)):
                    d.append((s, x.coordinate, "comment"))
                hx, hy = x.hyperlink, y.hyperlink
                if (hx and (hx.target, hx.location)) != (hy and (hy.target, hy.location)):
                    d.append((s, x.coordinate, "hyperlink"))
    for attr in ("creator", "lastModifiedBy"):
        if getattr(a.properties, attr) != getattr(b.properties, attr):
            d.append(("property", attr))
    return d


if __name__ == "__main__":
    if len(sys.argv) >= 3 and sys.argv[1] == "export":
        export(sys.argv[2], sys.argv[3] if len(sys.argv) > 3 else DIR)
    elif len(sys.argv) >= 2 and sys.argv[1] == "check":
        if len(sys.argv) < 3:
            sys.exit("用法：base_text.py check <底稿.xlsx>")
        xlsx = sys.argv[2]
        wb, cached = load()
        ref = openpyxl.load_workbook(xlsx)
        diff = compare(ref, wb)
        rv = openpyxl.load_workbook(xlsx, data_only=True)
        bad = [(s, c) for (s, c), v in cached.items() if rv[s][c].value != v]
        print(f"逐格比對 {xlsx}：差異 {len(diff)} 項；原檔存值不同 {len(bad)} 格")
        for x in diff[:20]:
            print("  ", x)
        sys.exit(1 if diff or bad else 0)
    else:
        print(__doc__)
