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
    a1n, n = re.subn(re.escape(prev) + r"(?=[（ ])", ver, a1, count=1)
    assert n == 1, a1[:80]
    rd["A1"].value = a1n + f"；{ver}（{built}）：" + (short or note.split("。")[0])
    hit = 0
    for r in range(2, rd.max_row + 1):
        v = rd.cell(r, 1).value
        if isinstance(v, str) and v.startswith(prev + "（"):
            rd.cell(r, 1).value = f"{ver}（{built}）：{note}。前一版：" + v
            hit += 1
    assert hit >= 1, "找不到版本列 " + prev
    return f"ver_note：{prev} → {ver}（{hit} 列）"
