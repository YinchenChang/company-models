"""同業法的年度權重：目標日（股價日＋12 個月）起算一年，落在各會計年度的比例；寫成公式，跟著每週換價走（2026-12-31）。

以前部分模型把權重寫死（例：2／12 × FY2027＋10／12 × FY2028，那是 10 月底股價日的比例），股價日往後移就停在舊值。
用法：建置程式在換價掛鉤之前呼叫 ntm_weights.add(wb)；公式裡用名稱 ntm_w27、ntm_w28、ntm_w29。
股價日讀 In 頁現價列標籤括號內的日期（每週換價會換），所以本檔不含任何日期輸入。
"""
from openpyxl.styles import Font
from openpyxl.workbook.defined_name import DefinedName


def add(wb, end27=(2027, 12, 31)):
    """end27＝FY2027 結束日。"""
    ws = wb["In"]; px = wb.defined_names["px"].attr_text.split("!")[1].replace("$", ""); row = int("".join(c for c in px if c.isdigit()))
    day = f'DATEVALUE(MID($B${row},FIND("（",$B${row})+1,10))'; y, m, d = end27
    e = lambda k: f"DATE({y + k},{m},{d})"
    part = lambda k: f"MAX(0,MIN(tgt_date+365,{e(k)})-MAX(tgt_date,{e(k - 1)}))/365"
    r = ws.max_row + 2; ws.cell(r, 1, "同業法目標時點與年度權重（隨股價日自動算）").font = Font(bold=True)
    for key, item, unit, f, fmt in (("tgt_date", "同業法目標時點＝股價日＋12 個月", "日期", f"=EDATE({day},12)", "yyyy-mm-dd"),
                                    ("ntm_w27", "目標時點起未來 12 個月：FY2027 權重", "%", "=" + part(0), "0.0%"),
                                    ("ntm_w28", "目標時點起未來 12 個月：FY2028 權重", "%", "=1-ntm_w27-ntm_w29", "0.0%"),
                                    ("ntm_w29", "目標時點起未來 12 個月：FY2029 權重", "%", "=" + part(2), "0.0%")):
        assert key not in wb.defined_names, key
        r += 1
        for j, v in enumerate((key, item, unit, None, f, None, "Derived", f"重疊日數 ÷ 365；FY2027 於 {y}-{m:02d}-{d:02d} 結束" if key != "tgt_date" else "股價日讀本頁現價列的日期，每週換價自動跟著變"), 1):
            if v is not None: ws.cell(r, j, v)
        ws.cell(r, 5).number_format = fmt
        wb.defined_names[key] = DefinedName(key, attr_text=f"In!$E${r}")


NOTE = ('="目標時點 "&TEXT(tgt_date,"yyyy-mm-dd")&"（股價日＋12 個月，自動算）起算的未來 12 個月：FY2027 "&TEXT(ntm_w27,"0.0%")'
        '&"、FY2028 "&TEXT(ntm_w28,"0.0%")&"、FY2029 "&TEXT(ntm_w29,"0.0%")')
