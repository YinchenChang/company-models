#!/usr/bin/env python3
"""HTML 一頁摘要產生器（A5；改寫自 OpenAI v0.6 的 tools/build_html.py）：
LibreOffice 重算 → 以具名範圍或「頁!列 ID」取值 → 單一靜態 HTML。

- 計算一律由 Excel 執行：基準與敏感度情境都是「改寫 Inputs（或 TK NonNV 快照格）→ LibreOffice 重算」後讀值；
  本程式只做取值、格式化與排版（含 SVG 幾何），不做任何模型計算。
- 敏感度情境定義在 tools/html_scenarios.yaml（值取自 Inputs 的低／高欄、TK_Link 的 Lo／Hi 具名格）。
- 每個數字以 <span class="n" data-ref data-y data-sc data-fmt data-v> 標示來源，title 顯示 Excel 位置；
  tests/test_html.py 以 engine（pycel）逐一比對。
- 取位寫法：具名範圍（多年範圍需指定年度）；「頁!列 ID」（年度欄 D–I＝2025–2030，未指定年度＝D 欄）；
  「頁!列 ID:欄」（指定欄，例 Funding!F88:G＝回流對照表的「模型付款」欄、SRC_ANT!SRC_ANT_373:F＝低欄）。
- 輸出單一檔案、離線可開：CSS 內嵌、圖表為內嵌 SVG、系統字型，無任何外部 URL。

用法：python3 tools/build_html.py [--outdir dist]
"""
from __future__ import annotations

import argparse
import html
import json
import os
import math
import re
import shutil
import sys
import tempfile
from pathlib import Path

import openpyxl
import yaml

REPO = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO))
sys.path.insert(0, str(REPO / "tests" / "parity"))
from engine import current_model_path, parse_ref  # noqa: E402

YEARS = [2025, 2026, 2027, 2028, 2029, 2030]
YEAR_COL = {y: chr(ord("D") + i) for i, y in enumerate(YEARS)}   # D–I＝2025–2030（各頁共同版面）
SCEN_FILE = REPO / "tools" / "html_scenarios.yaml"
MINUS = "−"
ROWID_RE = re.compile(r"[A-Z]{1,3}\d{1,3}|C\d{2,3}|INP_\d{3}|SRC_ANT_\d{3}")


# ── 取位：具名範圍或「頁!列 ID[:欄]」→（頁, 格, 列 ID）──────────────────────
class Locator:
    """以公式模式的活頁簿建立位址對照（不讀計算值）。"""

    def __init__(self, path: Path):
        wb = openpyxl.load_workbook(path)
        self.wb = wb
        self.names = {k: v.attr_text for k, v in wb.defined_names.items()}
        self.rowid: dict[tuple[str, str], int] = {}       # (頁, 列 ID) → 列號
        self.rowid_of: dict[tuple[str, int], str] = {}    # (頁, 列號) → 列 ID
        for ws in wb:
            for r in range(1, ws.max_row + 1):
                v = ws.cell(r, 1).value
                if isinstance(v, str) and ROWID_RE.fullmatch(v):
                    self.rowid.setdefault((ws.title, v), r)
                    self.rowid_of[(ws.title, r)] = v
        self.inputs = wb["Inputs"]

    def locate(self, ref: str, year: int | None = None) -> tuple[str, str, str]:
        if "!" in ref:
            sheet, rid = ref.split("!", 1)
            col = None
            if ":" in rid:
                rid, col = rid.split(":", 1)
            if re.fullmatch(r"[A-Z]+\d+", rid) and (sheet, rid) not in self.rowid:   # 直接格位（TK_Link!B4 等）
                return sheet, rid, rid
            r = self.rowid[(sheet, rid)]
            col = col or (YEAR_COL[year] if year is not None else "D")
            return sheet, f"{col}{r}", rid
        sheet, coord = parse_ref(self.names[ref])
        coord = coord.replace("$", "")
        if ":" in coord:
            a, _ = coord.split(":")
            r = int(re.sub(r"[A-Z]+", "", a))
            if year is None:
                raise ValueError(f"{ref} 是多年範圍，需指定年度")
            coord = f"{YEAR_COL[year]}{r}"
        r = int(re.sub(r"[A-Z]+", "", coord))
        return sheet, coord, self.rowid_of.get((sheet, r), "")

    def const(self, name: str):
        """單格具名範圍的常數值（公式模式活頁簿；只用於輸入格）。"""
        sheet, coord = parse_ref(self.names[name])
        return self.wb[sheet][coord.replace("$", "")].value

    # Inputs 的值／低／高欄（常數格）；TK NonNV 快照格的 Lo／Hi 具名格
    def input_cell(self, name: str, which: str):
        if name.startswith("TK_"):
            return self.const(name + {"val": "", "lo": "Lo", "hi": "Hi"}[which])
        sheet, coord = parse_ref(self.names[name])
        coord = coord.replace("$", "")
        r = int(re.sub(r"[A-Z]+", "", coord))
        col = {"val": "E", "lo": "F", "hi": "G"}[which]
        return self.inputs[f"{col}{r}"].value


def load_scenarios(path: Path = SCEN_FILE) -> dict:
    return yaml.safe_load(path.read_text(encoding="utf-8"))


def resolve_overrides(scn_id: str, loc: Locator, cfg: dict | None = None) -> dict[str, float]:
    """情境 → {INP_nnn 或 TK_NNV_*: 值}；值一律取自 Excel（Inputs 低／高欄、TK_Link Lo／Hi）。"""
    cfg = cfg or load_scenarios()
    out: dict[str, float] = {}
    for g in cfg["scenarios"][scn_id]:
        for name, spec in cfg["groups"][g]["set"].items():
            if spec in ("lo", "hi"):
                v = loc.input_cell(name, spec)
            elif isinstance(spec, dict) and "mul" in spec:
                v = loc.input_cell(name, "val") * loc.input_cell(spec["mul"], "val")
            elif isinstance(spec, (int, float)):
                v = spec
            else:
                raise ValueError(f"{g}.{name}: 不支援的寫法 {spec!r}")
            if v is None:
                raise ValueError(f"{g}.{name}: 欄位為空")
            out[name] = v
    return out


# ── 格式化（測試共用）───────────────────────────────────────────────────
def fmt(v, kind: str) -> str:
    if kind == "yr":
        return str(int(round(v)))
    if kind == "yt":                       # 年度或文字（例：首次缺口年「無」）
        return str(int(round(v))) if isinstance(v, (int, float)) else str(v)
    if kind == "pct0":
        x = round(v * 100)
        return f"{MINUS if x < 0 else ''}{abs(x):d}%"
    if kind == "pct1":
        x = round(v * 100, 1)
        return f"{MINUS if x < 0 else ''}{abs(x):.1f}%"
    m = re.fullmatch(r"(s?)f(\d)", kind)  # sfN：正值加「＋」
    if m:
        n = int(m.group(2))
        x = round(v, n)
        if x == 0:
            x = 0.0
        sign = MINUS if x < 0 else ("＋" if (m.group(1) and x > 0) else "")
        return f"{sign}{abs(x):,.{n}f}"
    if kind == "text":
        return str(v)
    raise ValueError(kind)


# ── 值來源（LibreOffice 重算後的 xlsx）──────────────────────────────────
def _compact_values(path: Path) -> dict[str, dict[str, object]]:
    """LibreOffice 重算後 xlsx 的快取值 → {頁: {座標: 值}}（只讀值、不讀公式；空格不存）。"""
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    out = {}
    for ws in wb.worksheets:
        d = {}
        for row in ws.iter_rows():
            for c in row:
                if c.value is not None and hasattr(c, "coordinate"):
                    d[c.coordinate] = c.value
        out[ws.title] = d
    wb.close()
    return out


class Values:
    def __init__(self, loc: Locator, books: dict[str, Path]):
        self.loc = loc
        self.wb = {k: _compact_values(p) for k, p in books.items()}   # v0.1.9：只存值（情境 150 個時省記憶體；不做計算）
        self.used: list[tuple] = []
        self.default_sc = "base"     # v0.1.7：頁尾各版更新紀錄以 v016（v0.1.6 當時的輸出）為預設情境，內容與前版相同

    def get(self, ref: str, year: int | None = None, sc: str | None = None):
        sc = sc or self.default_sc
        sheet, coord, _ = self.loc.locate(ref, year)
        v = self.wb[sc][sheet].get(coord)
        if v is None or v == "":
            raise ValueError(f"{sc}:{ref}@{year} 為空（{sheet}!{coord}）")
        if isinstance(v, str) and v.startswith("#"):
            raise ValueError(f"{sc}:{ref}@{year} 錯誤值 {v}")
        return v

    def title(self, ref: str, year: int | None, sc: str) -> str:
        sheet, coord, rid = self.loc.locate(ref, year)
        parts = [f"{sheet} {rid}".strip() if rid else sheet, coord]
        if "!" not in ref:
            parts.append(ref)
        if year is not None:
            parts.append(str(year))
        if sc != "base":
            parts.append(f"情境 {sc}")
        return "｜".join(parts)

    def n(self, ref: str, year: int | None = None, f: str = "f1", sc: str | None = None, cls: str = "") -> str:
        """可追溯的數字 span。"""
        sc = sc or self.default_sc
        v = self.get(ref, year, sc)
        self.used.append((ref, year, sc, f))
        y = "" if year is None else f' data-y="{year}"'
        c = f"n {cls}".strip()
        return (f'<span class="{c}" data-ref="{html.escape(ref)}"{y} data-sc="{sc}" data-fmt="{f}" '
                f'data-v="{html.escape(repr(v))}" title="{html.escape(self.title(ref, year, sc))}">{html.escape(fmt(v, f))}</span>')

    def t(self, ref: str, year: int | None = None, f: str = "f1", sc: str | None = None, **attrs) -> str:
        """SVG <text>，同樣帶 data-ref（測試一併比對）。"""
        sc = sc or self.default_sc
        v = self.get(ref, year, sc)
        self.used.append((ref, year, sc, f))
        y = "" if year is None else f' data-y="{year}"'
        a = " ".join(f'{k.replace("_", "-")}="{val}"' for k, val in attrs.items())
        return (f'<text {a} data-ref="{html.escape(ref)}"{y} data-sc="{sc}" data-fmt="{f}" data-v="{html.escape(repr(v))}">'
                f'<title>{html.escape(self.title(ref, year, sc))}</title>{html.escape(fmt(v, f))}</text>')

    def src(self, *refs: str) -> str:
        """圖表下方小字：Excel 位置（頁＋列 ID，具名範圍附註）。"""
        out = []
        for r in refs:
            multi = "!" not in r and ":" in self.loc.names.get(r, "")
            sheet, _, rid = self.loc.locate(r, YEARS[0] if ("!" in r or multi) else None)
            out.append(f"{sheet} {rid}" + ("" if "!" in r else f"（{r}）"))
        return '<p class="src">Excel：' + "、".join(dict.fromkeys(out)) + "</p>"


CSS = r"""
:root{--bg:#fbfaf7;--fg:#1d2329;--muted:#5d6670;--line:#d9dde1;--card:#ffffff;--accent:#0d5c63;
--rev:#2563a8;--cost:#c2410c;--gap:#b42318;--pos:#2f855a;--sub:#2563a8;--seat:#7fb2e5;--api:#5aa0d8;--ads:#a3c9ea;--net:#1d2329;--tgt:#7a3e9d;
--inf:#2f855a;--rd:#9ae6b4;--con:#4a5568;--own:#a0aec0;--amz:#d69e2e;--oai:#7a3e9d;--warn-bg:#fff4e5;--ok:#2f855a}
@media (prefers-color-scheme: dark){:root{--bg:#14181c;--fg:#e8ebee;--muted:#9aa4ae;--line:#323a42;--card:#1b2127;--accent:#5fc4cb;
--rev:#6aa7ea;--cost:#f08a4b;--gap:#ff7b72;--pos:#56c288;--sub:#6aa7ea;--seat:#3f6f9f;--api:#3f7fbf;--ads:#9cc7ee;--net:#e8ebee;--tgt:#c792ea;
--inf:#56c288;--rd:#2e6b4a;--con:#a0aec0;--own:#5a6573;--amz:#e6b450;--oai:#c792ea;--warn-bg:#2b2416;--ok:#56c288}}
*{box-sizing:border-box}
html{-webkit-text-size-adjust:100%}
body{margin:0;background:var(--bg);color:var(--fg);font:15px/1.6 -apple-system,BlinkMacSystemFont,"Segoe UI","PingFang TC","Microsoft JhengHei","Noto Sans CJK TC","Noto Sans TC","Heiti TC",sans-serif;font-variant-numeric:tabular-nums}
main{max-width:980px;margin:0 auto;padding:24px 16px 48px}
header h1{font-size:22px;line-height:1.3;margin:0 0 4px}
header .meta{color:var(--muted);font-size:13px}
section{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:18px 18px 14px;margin:16px 0}
h2{font-size:17px;margin:0 0 10px;display:flex;gap:8px;align-items:baseline}
h2 .no{color:var(--accent);font-weight:700}
h3{font-size:15px;margin:14px 0 6px}
p{margin:6px 0}
.lead{font-size:16px;font-weight:600;border-left:4px solid var(--gap);padding:6px 0 6px 12px;margin:4px 0 14px}
.kpis{display:grid;grid-template-columns:repeat(4,1fr);gap:10px}
.kpi{border:1px solid var(--line);border-radius:8px;padding:10px 12px}
.kpi .k{font-size:12px;color:var(--muted)}
.kpi .v{font-size:24px;font-weight:700;line-height:1.25}
.kpi .s{font-size:12px;color:var(--muted)}
.neg{color:var(--gap)}
.pos{color:var(--pos)}
.n{white-space:nowrap}
.src{font-size:11.5px;color:var(--muted);margin:4px 0 0}
.note{font-size:13px;color:var(--muted)}
.cw{overflow-x:auto;-webkit-overflow-scrolling:touch}
.tw{overflow-x:auto;-webkit-overflow-scrolling:touch;margin:8px 0}
table{border-collapse:collapse;width:100%;font-size:13px}
th,td{padding:5px 6px;border-bottom:1px solid var(--line);text-align:right;white-space:nowrap}
th:first-child,td:first-child{text-align:left;white-space:normal;min-width:9em}
thead th{color:var(--muted);font-weight:600;border-bottom:1.5px solid var(--muted)}
tr.em td{font-weight:700}
tr.sep td{border-top:1.5px solid var(--muted)}
svg{width:100%;height:auto;display:block}
svg text{fill:var(--fg);font-size:12px;font-family:inherit}
svg .tick{fill:var(--muted);font-size:11px}
svg .grid{stroke:var(--line);stroke-width:1}
svg .grid.zero{stroke:var(--muted)}
svg .lbl{font-size:11.5px}
svg .gaplbl{fill:var(--gap);font-weight:700;font-size:12px}
svg .poslbl{fill:var(--pos);font-weight:700;font-size:12px}
.legend{display:flex;flex-wrap:wrap;gap:4px 14px;font-size:12.5px;color:var(--muted);margin:2px 0 4px}
.legend i{display:inline-block;width:11px;height:11px;border-radius:2px;margin-right:5px;vertical-align:-1px}
.must{background:var(--warn-bg);border-radius:8px;padding:10px 12px;margin:10px 0}
ol,ul{padding-left:1.3em;margin:6px 0}
li{margin:4px 0}
.tag{display:inline-block;font-size:11.5px;border:1px solid var(--line);border-radius:4px;padding:0 5px;margin-right:4px;color:var(--muted)}
dl{display:grid;grid-template-columns:max-content 1fr;gap:4px 14px;font-size:13px;margin:6px 0}
dt{color:var(--muted)}dd{margin:0;word-break:break-all}
footer{color:var(--muted);font-size:12px;text-align:center;margin-top:20px}
@media (max-width:640px){
 main{padding:16px 12px 40px}
 .kpis{grid-template-columns:1fr 1fr}
 .kpi .v{font-size:20px}
 section{padding:14px 12px 10px}
 header h1{font-size:19px}
 table{font-size:11.5px}
 th,td{padding:4px 3px}
 th:first-child,td:first-child{min-width:6.5em}
 .cw svg{min-width:560px}
}
@media print{section{break-inside:avoid}}
"""


def build(outdir: Path) -> tuple[Path, Path, Values]:
    from parity_lib import lo_recalc, set_inputs

    model = current_model_path()
    loc = Locator(model)
    cfg = load_scenarios()
    # 環境變數 ANT_HTML_CACHE（只供重複產生時省時間）：情境重算結果放該資料夾，已存在且比模型新者沿用；不設時用暫存資料夾並於結束時刪除
    cache = os.environ.get("ANT_HTML_CACHE")
    tmp = Path(cache) if cache else Path(tempfile.mkdtemp(prefix="a5_html_"))
    books = {}
    for sc in cfg["scenarios"]:
        done = tmp / f"out_{sc}" / model.name
        if cache and done.exists() and done.stat().st_mtime > model.stat().st_mtime and (tmp / f"in_{sc}" / "overrides.json").exists() \
                and json.loads((tmp / f"in_{sc}" / "overrides.json").read_text(encoding="utf-8")) == {k: repr(v) for k, v in resolve_overrides(sc, loc, cfg).items()}:
            books[sc] = done
            continue
        src = tmp / f"in_{sc}" / model.name
        shutil.rmtree(src.parent, ignore_errors=True)
        src.parent.mkdir(parents=True)
        ov = resolve_overrides(sc, loc, cfg)
        if ov:
            set_inputs(model, src, ov)
        else:
            shutil.copy(model, src)
        books[sc] = lo_recalc(src, tmp / f"out_{sc}")
        (src.parent / "overrides.json").write_text(json.dumps({k: repr(v) for k, v in ov.items()}, ensure_ascii=False), encoding="utf-8")
    V = Values(loc, books)
    if V.get("CHK_Errors", None, "base") != 0:
        raise SystemExit("基準 CHK_Errors ≠ 0，不產生成品")

    stamp = model.name.split("_")[0]
    ver = re.search(r"_v([\d.]+)\.xlsx$", model.name).group(1)
    html_path = outdir / f"{stamp}_Anthropic收支模型_v{ver.replace('.', '_')}.html"
    xlsx_path = outdir / f"{stamp}_Anthropic收支模型_v{ver.replace('.', '_')}.xlsx"
    page = render(V, model, ver, stamp)
    outdir.mkdir(parents=True, exist_ok=True)
    html_path.write_text(page, encoding="utf-8")
    shutil.copyfile(model, xlsx_path)
    if not cache:
        shutil.rmtree(tmp, ignore_errors=True)
    return html_path, xlsx_path, V


def px_day() -> str:
    """現價的收盤日：讀 Val 頁「現價（YYYY-MM-DD 收盤）」列標籤（每週換價後會變）。"""
    ws = openpyxl.load_workbook(current_model_path(), read_only=True, data_only=True)["Val"]
    for (v,) in ws.iter_rows(min_col=1, max_col=1, values_only=True):
        m = re.match(r"現價（(\d{4}-\d\d-\d\d) 收盤）", str(v or ""))
        if m:
            return m.group(1)
    raise SystemExit("Val 找不到現價日")


def dist_xlsx_name(model: Path) -> str:
    """成品檔名（dist/），與 build() 的 xlsx_path 同規則；HTML 標頭與資料版本節印這個（v0.2.5：原印 model/ 內部檔名）。"""
    stamp = model.name.split("_")[0]
    ver = re.search(r"_v([\d.]+)\.xlsx$", model.name).group(1)
    return f"{stamp}_Anthropic收支模型_v{ver.replace('.', '_')}.xlsx"


# ── 頁面內容（v0.3.0 重寫：只呈現現行版；各舊版的更新紀錄留在 docs/reports 與 git 歷史）──────────
BLANK = {(2026, "COST_ComputeTopUp")}      # RevEst 頁 2027 年起才有值


def table(V: "Values", head: list[str], rows: list[tuple], years=None, sc=None) -> str:
    """rows：(標籤, 參照, 格式[, 粗體])；years 給定時每年一欄，否則一欄。"""
    out = []
    for lab, ref, f, *em in rows:
        cells = "".join("<td>—</td>" if (y, ref) in BLANK else f"<td>{V.n(ref, y, f, sc)}</td>" for y in years) if years else f"<td>{V.n(ref, None, f, sc)}</td>"
        out.append(f'<tr class="{"em" if em and em[0] else ""}"><td>{html.escape(lab)}</td>{cells}</tr>')
    return f'<div class="tw"><table><thead><tr>{"".join(f"<th>{html.escape(str(h))}</th>" for h in head)}</tr></thead><tbody>{"".join(out)}</tbody></table></div>'


def compare(V: "Values", rows: list[tuple]) -> str:
    """現行 對 v0.3.0 改動全關（＝v0.2.6 的算法）。rows：(標籤, 參照, 年或 None, 格式)。"""
    body = "".join(f"<tr><td>{html.escape(lab)}</td><td>{V.n(ref, y, f, 'v026')}</td><td>{V.n(ref, y, f)}</td></tr>" for lab, ref, y, f in rows)
    return f'<div class="tw"><table><thead><tr><th>項目</th><th>v0.2.6 的算法</th><th>現行</th></tr></thead><tbody>{body}</tbody></table></div>'


def render(V: Values, model: Path, ver: str, stamp: str) -> str:
    n = V.n
    Y26, F27 = YEARS[1:], YEARS[2:]
    date_disp = f"{stamp[:4]}-{stamp[4:6]}-{stamp[6:]}"
    ref = V.loc.names["VAL_SensTbl"].split("!")[1].replace("$", "")
    r0, r1 = (int(re.sub(r"[A-Z]+", "", x)) for x in ref.split(":"))
    sens = "".join(f'<tr><td>{n(f"Val!A{r}", None, "text")}</td><td>{n(f"Val!B{r}", None, "f1")}</td><td>{n(f"Val!C{r}", None, "f1")}</td></tr>' for r in range(r0, r1 + 1))
    est = [("方法一 每月淨增（基準）", "RevEst!V13"), ("方法二 客戶拆解（基準）", "RevEst!V18"), ("方法三 歷史同類公司（基準）", "RevEst!V19")]
    est_html = "".join(f'<tr><td>{lab}</td><td>{n(r, 2027, "f1")}</td><td>{n(r, 2028, "f1")}</td><td>—</td><td>—</td></tr>' for lab, r in est)
    est_html += "".join(f'<tr class="{"em" if nm == "REV_Est_Base" else ""}"><td>{lab}</td>' + "".join(f'<td>{n(nm, y, "f1")}</td>' for y in F27) + "</tr>"
                        for lab, nm in (("採用：低情境", "REV_Est_Lo"), ("採用：基準（三法中位數）", "REV_Est_Base"), ("採用：高情境", "REV_Est_Hi")))
    S = [f"""<header><h1>Anthropic 收支模型 v{ver}｜現行摘要</h1>
<div class="meta">{date_disp}｜資料 <code>{html.escape(dist_xlsx_name(model))}</code>｜Tokenomics {html.escape(str(V.get("TK_Link!B4")))}｜單位：十億美元，曆年制｜游標停在數字上可見來源位置｜閱讀版見「Anthropic 個股閱讀頁」</div></header>""",
         f"""<section id="s1"><h2>結論</h2>
<p class="lead">加權目標價 <b>${n("VAL_TP_W", None, "f2")}</b>，現價 ${n("VAL_Px", None, "f2")}（{px_day()} 收盤），上檔空間 <b>{n("VAL_Up_W", None, "pct1")}</b>，評等 <b>{n("VAL_Rating", None, "text")}</b>。
現金流折現 ${n("VAL_TP_DCF", None, "f2")}，同業比較（調整後）${n("VAL_TP_CompAdj", None, "f2")}，各半。</p>
<p class="note">{n("VAL_RatingNote", None, "text")}</p>
<h3>v0.3.0 到 v0.3.3 改了什麼（舊算法對現行）</h3>
{compare(V, [("營收總額 2026", "REV_GrossCapped", 2026, "f1"), ("營收總額 2027", "REV_GrossCapped", 2027, "f1"), ("營收總額 2028", "REV_GrossCapped", 2028, "f1"), ("營收總額 2030", "REV_GrossCapped", 2030, "f1"),
             ("算力成本 2030", "COST_Compute", 2030, "f1"), ("自由現金流 2030", "FND_FCF", 2030, "f1"), ("上市與私募淨額", "FND_IPONet", None, "f1")])}
<p class="note">目標價的逐項影響見 data/val_effects.csv 與 docs/reports/{stamp}_v{ver}.md。</p></section>""",
         f"""<section id="s2"><h2>營收估計（RevEst 頁）</h2>
<div class="tw"><table><thead><tr><th>營收總額</th>{"".join(f"<th>{y}</th>" for y in F27)}</tr></thead><tbody>{est_html}</tbody></table></div>
<p class="note">2027、2028 年取三種方法的中位數；2029、2030 年依每月淨增法的年增率往後推。輸入與來源在 Inputs（re_ 開頭）。</p>{V.src("REV_Est", "REV_Est_Base")}</section>""",
         f"""<section id="s3"><h2>收支與現金（基準情境）</h2>
{table(V, ["十億美元"] + Y26, [("營收總額", "REV_GrossCapped", "f1"), ("營收淨額", "REV_NetCapped", "f1"), ("算力成本", "COST_Compute", "f1"), ("　其中：尚未簽約的補足", "COST_ComputeTopUp", "f1"), ("覆蓋率（營收淨額 ÷ 全成本，倍）", "COST_Coverage", "f2", True),
                              ("自由現金流", "FND_FCF", "f1", True), ("年底現金", "FND_CashEnd", "f1"), ("供給 GW（IT 電力）", "CMP_SupplyGW", "f1")], Y26)}
{V.src("REV_GrossCapped", "COST_Compute", "COST_Coverage", "FND_FCF", "FND_CashEnd")}</section>""",
         f"""<section id="s4"><h2>估值</h2>
{table(V, ["項目", "值"], [("折現率 WACC", "VAL_WACC", "pct1"), ("永續成長率", "VAL_g", "pct1"), ("現金流折現每股：高情境", "VAL_TP_DCF_A", "f1"), ("現金流折現每股：基準", "VAL_TP_DCF_B", "f1"), ("現金流折現每股：低情境", "VAL_TP_DCF_C", "f1"),
                          ("目標時點起算 12 個月營收總額（基準）", "VAL_NTMRevT", "f1"), ("採用的同業倍數（營收，倍；基準）", "VAL_MultConsistent", "f1"), ("　＝同業企業價值 ÷ 自由現金流 中位數（倍）", "VAL_PeerEVFCF", "f1"), ("對照：同業企業價值 ÷ 營收 中位數（倍；v0.3.0 以前採用）", "VAL_PeerMult", "f1"),
                          ("淨現金", "VAL_NetCash", "f1"), ("評價股數（十億股）", "VAL_Shares", "f2")])}
<h3>敏感度（加權目標價，美元；一次改一項）</h3>
<div class="tw"><table><thead><tr><th>案例</th><th>一端</th><th>另一端</th></tr></thead><tbody>{sens}</tbody></table></div>
{V.src("VAL_TP_W", "VAL_TP_DCF", "VAL_TP_CompAdj", "VAL_PeerMult")}</section>""",
         f"""<section id="s5"><h2>檢查</h2><p>錯誤 {n("CHK_Errors", None, "f0")} 項、提示 {n("CHK_Warnings", None, "f0")} 項。</p></section>"""]
    body = "\n".join(S)
    return f"""<!DOCTYPE html>
<html lang="zh-Hant">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="color-scheme" content="light dark">
<title>Anthropic 收支模型 v{ver}</title>
<style>{CSS}</style>
</head>
<body>
<main>
{body}
<footer>Anthropic 收支模型 v{ver}｜產生器 tools/build_html.py｜{date_disp}</footer>
</main>
</body>
</html>
"""


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--outdir", type=Path, default=REPO / "dist")
    a = ap.parse_args()
    h, x, V = build(a.outdir)
    print(f"HTML：{h}（{h.stat().st_size:,} bytes；數字 {len(V.used)} 個）")
    print(f"Excel：{x}")


if __name__ == "__main__":
    main()
