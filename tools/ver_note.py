"""個股模型改版時更新活頁簿 README 頁的版本文字（不改數值）。

用法（建置腳本存檔前、每週換價 hook 之前）：
    import ver_note; ver_note.apply(wb, prev="v0.3.8", ver="v0.3.9", built="2026-12-06", note="……")
- A1：把第一個「<prev>（」或「<prev> 」改成 <ver>，並在句尾補「；<ver>（<built>）：<短說明>」。
- 以 <prev>（ 開頭的版本列：前面加「<ver>（<built>）：<note>。前一版：」。
說明文字不要寫「11-20」這類短日期（每週換價程式會改寫），寫「11 月 20 日」。
"""
import os
import re


def apply(wb, prev, ver, built, note, short=None):
    if os.environ.get("COORD_RUN"):   # 三層協調另一側讀數建置（tools/coord/alt_run.py）不跑換價後處理，版本文字不必改
        return "ver_note：COORD_RUN 略過"
    rd = wb["README"]
    a1 = rd["A1"].value
    a1n, n = re.subn(re.escape(prev) + r"(?=[（ ])", ver, a1, count=1)   # A1 首句沒寫現行版號的模型（例如 A1 停在早期版號）只在句尾補一段
    rd["A1"].value = a1n + f"；{ver}（{built}）：" + (short or note.split("。")[0])
    hit = 0
    for r in range(2, rd.max_row + 1):
        v = rd.cell(r, 1).value
        if isinstance(v, str) and v.startswith(prev + "（"):
            rd.cell(r, 1).value = f"{ver}（{built}）：{note}。前一版：" + v
            hit += 1
        elif isinstance(v, str) and v.startswith('="' + prev + "（"):   # 公式型版本列：字串常數每段 ≤200 字（Excel 上限 255）
            t = f"{ver}（{built}）：{note}。前一版："   # 先切段再逐段轉義引號，避免切點落在 "" 中間
            rd.cell(r, 1).value = "=" + "&".join('"' + t[i:i + 120].replace('"', '""') + '"' for i in range(0, len(t), 120)) + "&" + v[1:]
            hit += 1
    if hit == 0:   # 敏感度或協調另一側建置略過換價後處理時，版本文字還不存在；正式建置由 gen_html_json 的版本斷言把關
        return f"ver_note：找不到 {prev} 版本文字，略過"
    return f"ver_note：{prev} → {ver}（{hit} 列）"
