# v0.4.10（2026-12-16；Andy 2026-12-16「要補」）：FY2027 資料中心非 GPU（EPYC CPU 等）成長基準依公司 Q3 2026 法說重新檢討。
# 數值在輸入表 amd/data/inputs/in.csv（g_cpu27、g_srv27）與 build_amd.py 情境 A／C 專屬列；本檔只改版本文字與版號字串。
from openpyxl.styles import Alignment

VER, OLD, BUILT = "0.4.10", "0.4.9", "2026-12-16"
SHORT = "FY2027 資料中心 CPU 成長基準 50% 改 65%（依公司 11 月 3 日法說「2027 年伺服器營收翻倍」重新檢討）"
NOTE = ("FY2027 資料中心非 GPU（EPYC CPU 等）年增基準 50% 改 65%（低 30% 改 40%、高 70% 改 100%）。"
        "基準為自建估計：伺服器 CPU 市場顆數年增 40%（DIGITIMES 分項加總 +32.5%、TrendForce +40% 以上）× AMD 顆數份額 27% 升到 29% × 平均售價 +10%；"
        "高值＝公司 Q3 2026 法說（11 月 3 日）「2027 年伺服器營收翻倍」（前次說法為逾 70%），公司指引只作對照與區間高值。"
        "情境 A 的 FY2027 值 70% 改 100%、情境 C 30% 改 40%；FY2028–29 路徑不變。"
        "已知未改：FY2026 資料中心 GPU 與非 GPU 的拆分是假設值，第三季拆分（GPU 4.41、非 GPU 4.14 十億美元）與公司「第四季是資料中心 AI 規模首次超過 CPU 業務的一季」不一致，留待下次財報滾入時重新拆分")


def lit(t):
    t = t.replace('"', '""')
    return "&".join('"' + t[i:i + 200] + '"' for i in range(0, len(t), 200)) or '""'


def apply(wb):
    RD, SE = wb["README"], wb["Sens"]
    a1 = RD["A1"].value
    assert isinstance(a1, str) and a1.startswith("=") and f"模型 v{OLD}（" in a1, a1[:120]
    a1 = a1.replace(f"模型 v{OLD}（", f"模型 v{VER}（", 1).replace(f"build_id amd-v{OLD}-", f"build_id amd-v{VER}-", 1)
    RD["A1"].value = a1 + "&" + lit(f"；v{VER}（{BUILT}）：{SHORT}")
    rb = next(r for r in range(1, SE.max_row + 1) if str(SE.cell(r, 1).value or "").startswith("build_id（README、Sens、HTML"))
    bid = str(SE.cell(rb, 4).value)
    assert bid.startswith(f"amd-v{OLD}-"), bid
    SE.cell(rb, 4).value = bid.replace(f"amd-v{OLD}-", f"amd-v{VER}-", 1)
    rows = [r for r in range(1, RD.max_row + 1) if str(RD.cell(r, 1).value or "").startswith(f"v{OLD}（")]
    assert len(rows) == 1, rows
    ver_row = rows[0]
    old = RD.cell(ver_row, 1).value
    r = RD.max_row + 1
    RD.cell(r, 1, old); RD.cell(r, 1).alignment = Alignment(wrap_text=True, vertical="top")   # 前一版本版要點移到沿革（README 末）
    RD.cell(ver_row, 1).value = f"v{VER}（{BUILT}）：{NOTE}"
    H = wb["Hist"]
    hb = [x for x in range(1, H.max_row + 1) if H.cell(x, 1).value == "h_built"]
    assert len(hb) == 1 and H.cell(hb[0], 3).value == "=DATE(2026,11,21)", hb
    H.cell(hb[0], 3).value = "=DATE(2026,12,16)"   # 成品日（本版建置）
    return f"v0410_post：README!A{ver_row} 改本版要點，前版移 A{r}"
