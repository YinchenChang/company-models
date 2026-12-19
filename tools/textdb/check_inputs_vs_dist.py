#!/usr/bin/env python3
"""輸入表（data/inputs/in.csv）與成品 Excel 的 In 頁是否一致（規則檔《範圍_AI供應鏈》第 28 條：輸入以 CSV 為準）。

為什麼要查：搬家後，有些建置程式在套用輸入表「之後」又改寫 In 頁的格（例：fade_mA 連到 PL 頁、sbc_rev 改成最近四季公式）。
這時輸入表寫的值不會出現在成品裡，改了輸入表也不生效（Gemini G-S01 S01-818-01、G-A01R2 A02-tsmc-01／A02-mediatek-01，2026-12-13）。

查什麼：每個標準欄位的輸入表（欄位＝textdb_inputs.COLS），逐列對照成品 In 頁同一鍵（A 欄）那一列：
  低＝D 欄、基準＝E 欄、高＝F 欄、標記＝G 欄。
  來源（H 欄）不查：許多建置程式把輸入表的網址改寫成短標籤、網址移到 Sources 頁（program_fields 標 source），
  輸入表存的是原始網址，不是成品文字（2026-12-14 另有 35 列未標 source 而成品文字不同，待各模型改版時處理）。
  - 輸入表擁有的欄位（不在 program_fields）：必須等於成品。不等＝輸入表沒有生效 → 失敗。
  - 由程式產生的欄位（program_fields 列了 low／value／high／tag）：輸入表裡的值是給人讀的副本，也必須等於成品；
    不等＝副本過時 → 失敗（用 --fix 更新）。
不算差異的情形：
  - 每週換價掛鉤換過的格（<模型>/px_inputs.json 列出的 In 頁格）：輸入表是 11-20 錨點價，成品是最新收盤。
  - 輸入表寫的是範本（«…»、{…}、@@…@@、§…§、@名稱@、#名稱#），由建置程式換成實際位址：結構相同即可。
  - 只有數字寫法不同（0.670 對 0.67）、位址的 $、名稱前的底線（LibreOffice 對像位址的名稱自動加 _，已知問題 G-T07）。
  - 成品沒有 In 頁、或輸入表的鍵有一半以上不在 In 頁 A 欄（版面不同的模型，例：實體 AI 五條線、MiniMax）：略過並列出。
    markets/chip_bridge 一列有兩代（own_wide），只查第一代的低／基準／高，不查標記（G 欄是第二代的值）。
  - 成品：dist/ 頂層的 xlsx 應只有一個（同 ai-semis-build）；有多個時取檔名排序最後一個並提醒。

用法：
  python3 tools/textdb/check_inputs_vs_dist.py            查全部；有差異結束碼 1
  python3 tools/textdb/check_inputs_vs_dist.py amd alab   只查指定模型資料夾
  python3 tools/textdb/check_inputs_vs_dist.py --fix …    把差異欄位改成成品內容、並在 program_fields 標為由程式產生（不改成品）
"""
import csv
import glob
import io
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, HERE)
import textdb_inputs as T  # noqa: E402

COLMAP = (("low", 4), ("value", 5), ("high", 6), ("tag", 7))
TEXT = {"tag"}
_PXNOTE = re.compile(r"〔每週換價：[^〕]*〕")
NO_TAG = {"markets/chip_bridge"}
PH = r"(«[^»]*»|\{[^{}]*\}|@@[^@]+@@|§[^§]+§|@[A-Za-z_]\w*@|#[A-Za-z_]\w*#)"
REF = r"((('[^']+'|[A-Za-z_][\w.]*)!)?\$?[A-Z]{1,3}\$?(\d+|REF))"
_NUM = r"(?<![\w.])\d+\.\d+(?:[eE][-+]?\d+)?|(?<![\w.])\d+(?:[eE][-+]?\d+)?(?![\w.])"


def _nums(s):
    return re.sub(_NUM, lambda m: repr(float(m.group(0))), s)


def light(f):
    """只去掉寫法差異：空白、$、名稱前的底線、數字寫法。"""
    s = str(f).replace(" ", "").replace("$", "")
    s = re.sub(r"(?<![\w.])_([A-Za-z]\w*)", r"\1", s)
    return _nums(s).lower()


def shape(f):
    """結構：位址與範本都換成 REF。"""
    s = re.sub(PH, "REF", str(f).replace(" ", ""))
    s = re.sub(REF, "REF", s)
    s = re.sub(r"REF(:REF)+", "REF", s)      # 範圍 A1:B2 與單一位址、範本名稱視為同一結構（{pe_rng} 對 Val!C5:C9）
    s = re.sub(r"REF(REF)+", "REF", s)
    s = re.sub(r"(?<![\w.])_([A-Za-z]\w*)", r"\1", s)
    return _nums(s).lower()


def _close(a, b):
    try:
        a, b = float(a), float(b)
    except (TypeError, ValueError):
        return False
    return abs(a - b) <= 1e-9 * max(1.0, abs(a), abs(b))


def same(csv_text, cell, is_text=False):
    """輸入表的文字 csv_text 與成品格內容 cell 是否視為相同。is_text：標記（逐字比，去掉每週換價附註）。"""
    if is_text:
        a = _PXNOTE.sub("", csv_text or "").strip() or None
        b = _PXNOTE.sub("", str(cell)).strip() if cell not in (None, "") else None
        return a == b
    v = T._dec(csv_text)
    if v is None or cell is None:
        return v is None and cell in (None, "")
    if isinstance(v, str) and v.startswith("=") and isinstance(cell, str) and cell.startswith("="):
        if light(v) == light(cell):
            return True
        return bool(re.search(PH, v)) and shape(v) == shape(cell)
    if isinstance(v, (int, float)) and isinstance(cell, (int, float)) and not isinstance(cell, bool):
        return _close(v, cell)
    return str(v) == str(cell)


def enc_cell(cell):
    """成品格內容 → 輸入表文字。"""
    if hasattr(cell, "isoformat"):
        raise ValueError(f"日期值不能無損寫進輸入表：{cell!r}")
    return T._enc(cell)


def models(args):
    out = []
    for p in sorted(glob.glob(os.path.join(ROOT, "**", "data", "inputs", "in.csv"), recursive=True)):
        d = os.path.relpath(os.path.dirname(os.path.dirname(os.path.dirname(p))), ROOT).replace(os.sep, "/")  # Gemini S01-837-01：Windows 也用正斜線
        if "_待刪除" in d or (args and d not in args):
            continue
        out.append((d, p))
    return out


def check(d, p, fix=False):
    """回傳 (狀態, 差異清單, 修正數)。差異：(鍵, 欄位, 位址, 輸入表文字, 成品內容, 是否由程式產生)。"""
    import openpyxl
    with open(p, newline="", encoding="utf-8") as fh:
        text = fh.read()
    rd = csv.DictReader(io.StringIO(text))
    if rd.fieldnames != T.COLS:
        return "非標準欄位，略過", [], 0
    rows = list(rd)
    xs = sorted(x for x in glob.glob(os.path.join(ROOT, d, "dist", "*.xlsx")))
    if not xs:
        return "沒有成品，略過", [], 0
    if len(xs) > 1:
        print(f"提醒 {d}：dist/ 有 {len(xs)} 個 xlsx，取 {os.path.basename(xs[-1])}")
    wb = openpyxl.load_workbook(xs[-1])
    if "In" not in wb.sheetnames:
        return "成品沒有 In 頁，略過", [], 0
    ws = wb["In"]
    keyrow = {}
    for r in range(1, ws.max_row + 1):
        k = ws.cell(r, 1).value
        if isinstance(k, str) and k not in keyrow:
            keyrow[k] = r
    found = [r for r in rows if r["name"] in keyrow]
    if len(found) < 0.5 * len(rows):
        return f"版面不同（{len(found)}／{len(rows)} 個鍵在 In 頁 A 欄），略過", [], 0
    hooked = set()
    pj = os.path.join(ROOT, d, "px_inputs.json")
    if os.path.exists(pj):
        hooked = {it["cell"] for it in json.load(open(pj, encoding="utf-8"))["items"] if it["sheet"] == "In"}
    diffs, nfix = [], 0
    for r in found:
        prog = [f for f in r["program_fields"].split(";") if f]
        rr = keyrow[r["name"]]
        for fld, col in COLMAP:
            if fld in TEXT and d in NO_TAG:
                continue
            c = ws.cell(rr, col)
            if c.coordinate in hooked:
                continue
            if same(r[fld], c.value, fld in TEXT):
                continue
            diffs.append((r["name"], fld, f"In!{c.coordinate}", r[fld], c.value, fld in prog))
            if fix:
                try:
                    r[fld] = _PXNOTE.sub("", str(c.value)).strip() if fld in TEXT else enc_cell(c.value)
                except ValueError as e:
                    print(f"  {d} {r['name']} {fld}：{e}（未修）")
                    continue
                if fld not in prog:
                    prog.append(fld)
                order = ["low", "value", "high", "tag", "source", "source2"]
                r["program_fields"] = ";".join(sorted(prog, key=lambda f: order.index(f) if f in order else 99))
                nfix += 1
    if fix and nfix:
        nl = "\r\n" if "\r\n" in text else "\n"
        with open(p, "w", newline="", encoding="utf-8") as fh:
            w = csv.DictWriter(fh, fieldnames=T.COLS, lineterminator=nl)
            w.writeheader()
            w.writerows(rows)
    return "已查", diffs, nfix


def main():
    argv = sys.argv[1:]
    fix = "--fix" in argv
    args = [a.replace("\\", "/").rstrip("/") for a in argv if a != "--fix"]
    bad = skipped = n = 0
    for d, p in models(args):
        st, diffs, nfix = check(d, p, fix)
        if st != "已查":
            skipped += 1
            print(f"略過 {d}：{st}")
            continue
        n += 1
        for k, fld, addr, s, cell, prog in diffs:
            why = "由程式產生的欄位，輸入表副本過時" if prog else "輸入表的值沒有出現在成品（被建置程式改寫或未套用）"
            print(f"差異 {d} {k} {fld} {addr}：輸入表 {s!r}｜成品 {cell!r}｜{why}")
        if diffs and not fix:
            bad += 1
        if nfix:
            print(f"已修 {d}：{nfix} 個欄位改成成品內容並標為由程式產生")
    print(f"查 {n} 個模型；{bad} 個有差異；略過 {skipped} 個")
    sys.exit(1 if bad else 0)


if __name__ == "__main__":
    main()
