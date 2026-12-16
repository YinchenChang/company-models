# v0.4.11（2026-12-16；Andy 2026-12-16「兩項都做」）：FY2026 資料中心 GPU／非 GPU 拆分與第四季分部假設對齊公司 Q3 2026 法說。
# 數值在輸入表 amd/data/inputs/in.csv（ng_q3、ng_q4、q4_cli、q4_gam、q4_emb）；本檔只改版本文字與版號字串。
from openpyxl.styles import Alignment

VER, OLD, BUILT = "0.4.11", "0.4.10", "2026-12-16"
SHORT = "FY2026 資料中心 GPU／非 GPU 拆分與第四季分部假設對齊公司 11 月 3 日法說（第四季資料中心 AI 首次超過伺服器業務）"
NOTE = ("FY2026 第三、四季資料中心 GPU／非 GPU 拆分與第四季分部假設，對齊公司 Q3 2026 法說（11 月 3 日）。"
        "第三季非 GPU 季增 8% 改 34%（非 GPU 4.14 改 5.13 十億美元；依 Next Platform 估計，公司說法推得的下限為 4.27）；"
        "第四季非 GPU 季增 6% 改 10%（假設；公司稱第四季資料中心 AI 以金額計遠高於伺服器業務）。"
        "第四季 Client 季增 −5% 改 −22%、Gaming −10% 改 −22%（公司：兩者合計季減逾 20%）、Embedded +3% 改 +12%（公司：雙位數季增）；"
        "資料中心為營收指引減其他分部，12.36 改 12.86 十億美元，季增 50.4%，與公司「約 50%」相符。"
        "FY2026 非 GPU 15.70 改 17.95、GPU 17.70 改 15.94 十億美元。公司不揭露 GPU 與 CPU 拆分，以上拆分仍是假設值")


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
    return f"v0411_post：README!A{ver_row} 改本版要點，前版移 A{r}"
