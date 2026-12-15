"""趨勢活頁簿的寫入器（三層共用同一格式）。只寫值與來源，不含公式；基準列的值由各層 build_trend 從現行基準活頁簿抄出，
並由 check_trend 的 --verify 逐點對回基準活頁簿（值不同即 ERROR），所以趨勢活頁簿不會與基準漂移。"""
from __future__ import annotations

import datetime as dt

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from trend_svg import CHART_COLS, POINT_COLS, TABLE_COLS, TROW_COLS

HDR_FILL = PatternFill("solid", fgColor="E3F0F0")
WIDTHS_C = [7, 34, 9, 10, 9, 14, 12, 22, 30, 60, 11, 80, 16]
WIDTHS_P = [7, 30, 11, 9, 13, 14, 9, 17, 6, 8, 6, 58, 40]
WIDTHS_T = [7, 34, 9, 10, 60, 60, 11, 80, 16]
WIDTHS_R = [7, 6] + [16] * 8 + [6, 17, 58, 40]


def write_trend_xlsx(path: str, layer: str, base_file: str, charts: list[dict], points: list[dict], notes: list[str] | None = None,
                     tables: list[dict] | None = None, table_rows: list[dict] | None = None, intro: str | None = None):
    """charts：依 CHART_COLS 的 dict；points：依 POINT_COLS 的 dict。
    v2.0（五張圖＋五張表）：tables 依 TABLE_COLS（欄名以「｜」分隔）、table_rows 依 TROW_COLS（欄1–欄8）；intro＝頁首導讀（最多三行）。"""
    wb = Workbook()
    ws = wb.active
    ws.title = "README"
    rows = [
        (f"{layer} 趨勢活頁簿（網頁開頭趨勢圖的唯一資料來源）", None),
        ("層級", layer),
        ("基準活頁簿", base_file),
        ("產生日", dt.date.today().isoformat()),
        ("規格", "repo YinchenChang/company-models docs/plan/nomics趨勢圖規格.md"),
        ("讀法", "Trend_Charts＝每張圖一列（標題、讀數、圖說）；Trend＝圖上每一點一列（值、性質、標記、來源）。網頁只讀這兩張表，不做計算。"),
        ("性質", "實績＝已公布（實線）；自揭＝公司自揭、無第二來源（空心點）；基準＝本庫基準（虛線）；區間低／區間高＝輸入區間（色帶）；參照＝第三方（灰線）。"),
        ("限制", "本檔不含公式，不是基準；基準值以基準活頁簿為準。基準列由本層 build_trend.py 從基準活頁簿抄出，build_trend.py --verify 逐點對回。"),
    ]
    if tables:
        rows.insert(5, ("規格版本", "v2.0（五張圖＋五張表）"))
        rows.insert(6, ("導讀", intro or ""))
        rows.append(("表", "Trend_Tables＝每張表一列（標題、欄名、摘要、說明）；Trend_TableRows＝表上每一列（欄1–欄8、標記、來源）。數字格存數字，網頁只做格式化。"))
    for n in notes or []:
        rows.append(("說明", n))
    for r in rows:
        ws.append(list(r))
    ws["A1"].font = Font(bold=True, size=13)
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 120
    sheets = [("Trend_Charts", CHART_COLS, charts, WIDTHS_C), ("Trend", POINT_COLS, points, WIDTHS_P)]
    if tables:
        sheets += [("Trend_Tables", TABLE_COLS, tables, WIDTHS_T), ("Trend_TableRows", TROW_COLS, table_rows or [], WIDTHS_R)]
    for name, cols, data, widths in sheets:
        s = wb.create_sheet(name)
        s.append(cols)
        for c in s[1]:
            c.font = Font(bold=True)
            c.fill = HDR_FILL
        for d in data:
            s.append([d.get(c) for c in cols])
        for i, w in enumerate(widths, 1):
            s.column_dimensions[get_column_letter(i)].width = w
        s.freeze_panes = "A2"
        s.auto_filter.ref = s.dimensions
        for row in s.iter_rows(min_row=2):
            for c in row:
                c.alignment = Alignment(vertical="top", wrap_text=c.column_letter in ("J", "L") and name == "Trend_Charts")
    wb.save(path)
    return path
