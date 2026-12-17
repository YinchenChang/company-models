# -*- coding: utf-8 -*-
"""閱讀頁獨立複核（API 版，Batch API）。

對每一頁，把「頁面文字、登錄清單、模型活頁簿的儲存格」交給未參與製作的模型複核，
結果寫到 tools/page_review/out/<run>/。只用 Python 標準函式庫；驗證見 tools/anthropic_auth.py。
用法（由 .github/workflows/page-review.yml 執行）：python3 tools/page_review/review.py
設定讀 tools/page_review/request.json：
  run        本次名稱（輸出資料夾）
  model      模型 ID（例 claude-opus-5-5）；可用 models 給多個，各跑一次作比較
  effort     low／medium／high／xhigh／max
  pages      頁名清單，或 "all"
  max_usd    預估花費超過就不送出
  collect    （選填）{"<model>": "<batch id>"}：不重送，只取回先前批次的結果
"""
import csv
import html
import json
import os
import re
import subprocess
import sys
import time
import urllib.error
import urllib.request

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(REPO, "tools"))
import anthropic_auth  # noqa: E402

csv.field_size_limit(10 ** 9)
PRICE = {"claude-opus-5-5": (4.0, 20.0), "claude-fable-5-2": (8.0, 40.0), "claude-sonnet-5-5": (2.0, 10.0)}   # 美元／百萬 token（輸入、輸出）
BATCH_DISCOUNT = 0.5
SHEET_FULL = 120_000      # 一張表在這個字數內：值與算式都給
SHEET_VALUES = 160_000    # 超過上面、在這個字數內：只給值；再超過：只給登錄清單引用到的列與表頭
CELL_MAX = 700            # 單格文字上限（長篇版本說明會截斷，截斷處標「…（截）」）
POLL_MAX_MIN = int(os.environ.get("POLL_MAX_MIN", "300"))

SYSTEM = """你是「未參與製作的獨立核對者」，做第二輪複核。對象是一頁給投資決策者閱讀的「個股閱讀頁」（由程式從個股模型活頁簿產生的 HTML，這裡給的是抽出的文字）。
你會拿到三份材料：<page> 頁面文字（含圖表上的標籤與數值）；<ledger> 登錄清單（頁上每個數字的名稱、值、來源儲存格）；<workbook> 模型活頁簿的儲存格（表名、列號、欄位＝值，大括號內是算式）。
已由程式確認：登錄清單的值與活頁簿儲存格逐格相等。所以你不必重做逐格比對，請把力氣放在程式做不到的事：

1. 頁上的數字與說法是否對得上材料：頁面文字寫的數字（含四捨五入、單位、幣別、年度、情境）是否等於登錄清單的值；登錄的來源格，其列標題與欄標題是否真的是頁面所說的那個東西（例如頁面說「FY2028 每股盈餘」，來源格是否真的是 FY2028、是否同一口徑）。
2. 文字敘述是否成立：每一句有方向、因果、比較、排序、門檻、「只有…才」「都」「仍」「最大」「X 倍」「差 X 個百分點」的句子，用材料裡的數字實際驗算（寫出算式）。歸因的句子要對回模型的分解列。
3. 口徑是否一致：同一個比較的兩邊是否同年、同情境、同會計口徑（GAAP／非 GAAP、會計年度／日曆年）、同時點；「低／高」是否被誤當成「保守／樂觀」；同一頁裡同一個詞（例如「基準」）是否指兩件不同的事；價格不要被算成「量」。
4. 頁內前後是否一致：橫幅、重點、各節、圖標題、表格之間同一個數字或同一個結論是否一致；評等與上檔空間是否對得上頁面自己寫的評等門檻；圖標題的數字是否與圖內資料同口徑。
5. 會誤導讀者的呈現：標題與內容不符、把模型假設寫成事實、把別家公司的數字寫成本頁事實、該標「本頁計算」卻沒標。只列會改變讀者判斷的，不提版面美觀的意見。

不要做的事：不評論模型假設本身對不對（那不是這一頁的錯）；若材料顯示模型本身前後矛盾或說明過時，放進 model_doubts，不算頁面錯誤。不臆測材料以外的事實；材料不足以判斷的放進 unchecked。不讚美、不重述頁面內容。
嚴重度：「必修」＝數字錯、說法與材料相反或不成立、口徑錯置而會改變讀者結論；「建議」＝說法不精確但不改變結論；每一項都要附依據（儲存格位置與驗算）。寧可少列而每項都站得住，沒有把握的不要列為必修。

只輸出一個 JSON 物件（不要 Markdown 圍欄、不要其他文字），用繁體中文（台灣用語）：
{"conclusion": "一句話結論", "checked": "實際驗算了哪些類別、大約幾項",
 "findings": [{"severity": "必修|建議", "where": "頁面的節或圖表", "quote": "頁面原文（短）", "problem": "問題", "evidence": "儲存格位置與驗算", "fix": "建議改成什麼"}],
 "model_doubts": [{"where": "表名與儲存格", "issue": "疑點"}],
 "unchecked": ["無法核對的部分與原因"]}"""


SYSTEM_SOURCES = SYSTEM.replace(
    "對象是一頁給投資決策者閱讀的「個股閱讀頁」（由程式從個股模型活頁簿產生的 HTML，這裡給的是抽出的文字）。",
    "對象是一頁給投資決策者閱讀的產業層「Nomics 閱讀頁」（由程式從底層資料檔產生的 HTML，這裡給的是抽出的文字）。").replace(
    "<workbook> 模型活頁簿的儲存格（表名、列號、欄位＝值，大括號內是算式）。",
    "<sources> 這一頁讀的底層資料檔（JSON、CSV 原樣；活頁簿則是指定工作表的儲存格）。").replace(
    "已由程式確認：登錄清單的值與活頁簿儲存格逐格相等。所以你不必重做逐格比對，",
    "已由程式確認：頁面與登錄清單可由這些資料檔重新產生、結果逐位元組相同。所以你不必懷疑數字是否出自這些檔，").replace(
    "儲存格位置與驗算", "資料檔的鍵名或列與驗算").replace("表名與儲存格", "資料檔與鍵名")
assert SYSTEM_SOURCES.count("Nomics") == 1 and "<sources>" in SYSTEM_SOURCES


# ---------- 材料 ----------
def _path(x):
    a = os.path.join(HERE, "input", x)
    return a if os.path.exists(a) else os.path.join(REPO, x)


def sources_text(specs):
    """specs：repo 相對路徑或萬用字元（取排序最後一個）；活頁簿可寫「路徑::工作表」只取該表。"""
    import glob
    parts = []
    for spec in specs:
        pat, _, sheet = spec.partition("::")
        hits = sorted(glob.glob(os.path.join(REPO, pat)))
        assert hits, spec
        f = hits[-1]
        rel = os.path.relpath(f, REPO)
        if f.endswith(".xlsx"):
            body = workbook_text(rel, set(), only=sheet or None)
        elif f.endswith(".json"):
            body = json.dumps(json.load(open(f, encoding="utf-8")), ensure_ascii=False, separators=(",", ":"))
        else:
            body = open(f, encoding="utf-8-sig").read()
        parts.append(f"### 檔案 {rel}" + (f"（工作表 {sheet}）" if sheet else "") + f"\n{body}")
    return "\n\n".join(parts)

def page_text(path):
    t = open(path, encoding="utf-8").read()
    t = re.sub(r"(?s)<(style|script)\b.*?</\1>", "", t)

    def svg(m):
        s = m.group(0)
        tips = re.findall(r'data-tip="([^"]*)"', s)
        labs = [re.sub(r"<[^>]+>", "", x) for c, x in re.findall(r'(?s)<text[^>]*class="([^"]*)"[^>]*>(.*?)</text>', s) if "tick" not in c]
        return "\n[圖] 資料點：" + "；".join(tips) + "\n[圖] 圖上文字：" + "｜".join(x for x in labs if x.strip()) + "\n"
    t = re.sub(r"(?s)<svg\b.*?</svg>", svg, t)
    t = re.sub(r"(?i)</(td|th)>", " | ", t)
    t = re.sub(r"(?i)<h([1-4])[^>]*>", lambda m: "\n" + "#" * int(m.group(1)) + " ", t)
    t = re.sub(r"(?i)<summary[^>]*>", "\n[可展開] ", t)
    t = re.sub(r"(?i)<(br|/p|/div|/tr|/li|/h[1-6]|/summary|/details|/table|/section|/figcaption)\b[^>]*>", "\n", t)
    t = html.unescape(re.sub(r"<[^>]+>", "", t))
    return re.sub(r"\n\s*\n+", "\n", re.sub(r"[ \t]+", " ", t)).strip()


def ledger_text(path):
    led = json.load(open(path, encoding="utf-8"))
    rows, refs = [], set()
    for e in led:
        v = e.get("value")
        if isinstance(v, float):
            v = repr(round(v, 10))
        rows.append(f"{e.get('fig', '')} | {e.get('label', '')} | {v} | {e.get('source', '')}")
        m = re.fullmatch(r"([^!]+)!([A-Z]+)(\d+)", str(e.get("source", "")))
        if m:
            refs.add((m.group(1), int(m.group(3))))
    return "圖表或節 | 名稱 | 值 | 來源\n" + "\n".join(rows), refs


def workbook_text(relpath, refs, only=None):
    out = os.path.join("/tmp/page_review_cells", re.sub(r"\W+", "_", relpath))
    os.makedirs(out, exist_ok=True)
    subprocess.run([sys.executable, os.path.join(REPO, "tools/textdb/export_cells.py"), os.path.join(REPO, relpath), "--out", out],
                   check=True, capture_output=True)
    sheets, order = {}, []
    for r in csv.DictReader(open(os.path.join(out, "cells.csv"), encoding="utf-8")):
        m = re.fullmatch(r"([A-Z]+)(\d+)", r["cell"])
        if not m or (only and r["sheet"] != only):
            continue
        if r["sheet"] not in sheets:
            sheets[r["sheet"]] = {}
            order.append(r["sheet"])
        v = r["value"] if len(r["value"]) <= CELL_MAX else r["value"][:CELL_MAX] + "…（截）"
        f = r["formula"] if r["formula"] and r["formula"] != r["value"] else ""
        sheets[r["sheet"]].setdefault(int(m.group(2)), []).append((m.group(1), v, f))

    def render(rows, with_formula, keep=None):
        lines = []
        for n in sorted(rows):
            if keep is not None and n not in keep:
                continue
            cells = [f"{c}={v}" + (" {" + (f if len(f) <= 240 else f[:240] + "…") + "}" if with_formula and f else "") for c, v, f in rows[n]]
            lines.append(f"{n}: " + "; ".join(cells))
        return "\n".join(lines)

    parts = []
    for s in order:
        rows = sheets[s]
        full = render(rows, True)
        if len(full) <= SHEET_FULL:
            parts.append(f"## 表 {s}（值與算式）\n{full}")
            continue
        vals = render(rows, False)
        if len(vals) <= SHEET_VALUES:
            parts.append(f"## 表 {s}（表太大，只列值、不列算式）\n{vals}")
            continue
        keep = set(range(1, 9)) | {n for sh, n in refs if sh == s}
        parts.append(f"## 表 {s}（表太大：共 {len(rows)} 列，只列表頭前 8 列與登錄清單引用到的 {len(keep & set(rows))} 列，其餘省略；省略的部分請列入 unchecked 而不是當成不存在）\n{render(rows, True, keep)}")
    return "\n\n".join(parts)


def build(page):
    lt, refs = ledger_text(_path(page["ledger"]))
    if page.get("sources"):
        return (f"頁名：{page['name']}（{page['ver']}）\n\n<page>\n{page_text(_path(page['html']))}\n</page>\n\n"
                f"<ledger>\n{lt}\n</ledger>\n\n<sources>\n{sources_text(page['sources'])}\n</sources>\n\n"
                "請依系統指示複核這一頁，只輸出 JSON 物件。")
    return (f"頁名：{page['name']}（{page['ver']}）；模型活頁簿：{page['wb']}\n\n"
            f"<page>\n{page_text(os.path.join(HERE, 'input', page['html']))}\n</page>\n\n"
            f"<ledger>\n{lt}\n</ledger>\n\n<workbook>\n{workbook_text(page['wb'], refs)}\n</workbook>\n\n"
            "請依系統指示複核這一頁，只輸出 JSON 物件。")


# ---------- API ----------
def api(path, body=None, method="GET"):
    req = urllib.request.Request(f"https://api.anthropic.com/v1/{path}",
                                 data=json.dumps(body).encode() if body is not None else None, method=method,
                                 headers={**anthropic_auth.headers(), "anthropic-version": "2023-06-01", "content-type": "application/json"})
    try:
        with urllib.request.urlopen(req, timeout=600) as r:
            return r.read().decode()
    except urllib.error.HTTPError as e:
        raise RuntimeError(f"API {method} {path} 失敗（HTTP {e.code}）：{e.read()[:800].decode('utf-8', 'replace')}") from None


def cost(model, usage):
    u = usage or {}
    pin, pout = PRICE[model]
    tin = u.get("input_tokens", 0) + 1.25 * u.get("cache_creation_input_tokens", 0) + 0.1 * u.get("cache_read_input_tokens", 0)
    return (tin * pin + u.get("output_tokens", 0) * pout) / 1e6 * BATCH_DISCOUNT


def parse(text):
    m = re.search(r"\{.*\}", text, re.S)
    if not m:
        return None
    try:
        return json.loads(m.group(0))
    except Exception:
        return None


def to_md(name, model, rec):
    r = rec.get("review")
    head = f"# {name}：獨立複核（{model}）\n\n"
    if not r:
        return head + f"未取得可解析的結果（{rec.get('stop')}）。原始輸出末段：\n\n{rec.get('raw', '')[-1500:]}\n"
    L = [head + f"**結論**：{r.get('conclusion', '')}\n\n**驗算範圍**：{r.get('checked', '')}\n"]
    L.append("\n## 發現\n")
    if r.get("findings"):
        for i, f in enumerate(r["findings"], 1):
            L.append(f"{i}. 【{f.get('severity', '')}】{f.get('where', '')}\n   - 原文：{f.get('quote', '')}\n   - 問題：{f.get('problem', '')}\n   - 依據：{f.get('evidence', '')}\n   - 建議：{f.get('fix', '')}")
    else:
        L.append("無。")
    L.append("\n## 模型疑點（不算頁面錯誤）\n")
    L += [f"- {d.get('where', '')}：{d.get('issue', '')}" for d in r.get("model_doubts") or []] or ["無。"]
    L.append("\n## 未能核對\n")
    L += [f"- {x}" for x in r.get("unchecked") or []] or ["無。"]
    L.append(f"\n（用量：輸入 {rec['usage'].get('input_tokens', 0):,}、輸出 {rec['usage'].get('output_tokens', 0):,} token；{rec['cost']:.2f} 美元）")
    return "\n".join(L) + "\n"


def main():
    req = json.load(open(os.path.join(HERE, "request.json"), encoding="utf-8"))
    man = json.load(open(os.path.join(HERE, "input", "manifest.json"), encoding="utf-8"))
    pages = [p for p in man if req["pages"] == "all" or p["name"] in req["pages"]]
    models = req.get("models") or [req["model"]]
    effort = req.get("effort", "high")
    outdir = os.path.join(HERE, "out", req["run"])
    os.makedirs(outdir, exist_ok=True)
    ids = {f"p{i:03d}": p for i, p in enumerate(man)}
    ids = {k: p for k, p in ids.items() if p in pages}
    collect = req.get("collect") or {}
    batches = {}
    if len(collect) < len(models):
        prompts = {k: build(p) for k, p in ids.items()}
        chars = sum(len(x) for x in prompts.values())
        est_tok = chars / 1.4      # 試跑實測：每 token 約 1.41 字
        est = sum((est_tok * PRICE[m][0] + len(prompts) * 25_000 * PRICE[m][1]) / 1e6 * BATCH_DISCOUNT for m in models if m not in collect)
        print(f"{len(prompts)} 頁、材料 {chars:,} 字、粗估輸入 {est_tok:,.0f} token；預估花費 {est:.1f} 美元（上限 {req['max_usd']}）", flush=True)
        for k, p in ids.items():
            print(f"  {p['name']}: {len(prompts[k]):,} 字", flush=True)
        if est > float(req["max_usd"]):
            print("預估超過上限，不送出。")
            sys.exit(1)
    for m in models:
        if m in collect:
            batches[m] = collect[m]
            continue
        params = {"model": m, "max_tokens": 48000, "output_config": {"effort": effort}}
        reqs = [{"custom_id": k, "params": {**params, "system": SYSTEM_SOURCES if p.get("sources") else SYSTEM,
                                            "messages": [{"role": "user", "content": prompts[k]}]}} for k, p in ids.items()]
        b = json.loads(api("messages/batches", {"requests": reqs}, "POST"))
        batches[m] = b["id"]
        print("已送出批次", m, b["id"], len(reqs), flush=True)
    json.dump({"batches": batches, "submitted_utc": time.strftime("%F %T", time.gmtime())}, open(os.path.join(outdir, "batches.json"), "w"), indent=1)
    summary, t0, pending = {"run": req["run"], "effort": effort, "models": {}}, time.time(), dict(batches)
    while pending and time.time() - t0 < POLL_MAX_MIN * 60:
        for m, bid in list(pending.items()):
            b = json.loads(api(f"messages/batches/{bid}"))
            if b["processing_status"] != "ended":
                continue
            del pending[m]
            tag = m.replace("claude-", "")
            tot, n_ok, n_find, n_must, rows = 0.0, 0, 0, 0, []
            for line in api(f"messages/batches/{bid}/results").splitlines():
                if not line.strip():
                    continue
                it = json.loads(line)
                p = ids.get(it["custom_id"])
                if p is None:
                    continue
                rec = dict(page=p["name"], model=m, batch=bid, stop=it["result"]["type"], review=None, usage={}, cost=0.0, raw="")
                if it["result"]["type"] == "succeeded":
                    msg = it["result"]["message"]
                    text = "".join(x.get("text", "") for x in msg["content"] if x.get("type") == "text")
                    rec.update(stop=msg.get("stop_reason", ""), usage=msg.get("usage") or {}, cost=cost(m, msg.get("usage")), review=parse(text), raw=text)
                else:
                    rec["raw"] = json.dumps(it["result"], ensure_ascii=False)[:1500]
                tot += rec["cost"]
                if rec["review"]:
                    n_ok += 1
                    fs = rec["review"].get("findings") or []
                    n_find += len(fs)
                    n_must += sum(1 for f in fs if f.get("severity") == "必修")
                    rec["raw"] = ""
                rows.append(rec)
                open(os.path.join(outdir, f"{p['name']}_{tag}.md"), "w", encoding="utf-8").write(to_md(p["name"], m, rec))
            with open(os.path.join(outdir, f"results_{tag}.jsonl"), "w", encoding="utf-8") as fo:
                for rec in sorted(rows, key=lambda r: r["page"]):
                    fo.write(json.dumps(rec, ensure_ascii=False) + "\n")
            summary["models"][m] = dict(batch=bid, pages=len(rows), parsed=n_ok, findings=n_find, must_fix=n_must, cost_usd=round(tot, 2),
                                        input_tokens=sum(r["usage"].get("input_tokens", 0) for r in rows),
                                        output_tokens=sum(r["usage"].get("output_tokens", 0) for r in rows))
            print("完成", m, json.dumps(summary["models"][m], ensure_ascii=False), flush=True)
        if pending:
            time.sleep(45)
    summary["pending"] = pending
    json.dump(summary, open(os.path.join(outdir, "summary.json"), "w"), ensure_ascii=False, indent=1)
    if pending:
        print("仍在處理、未取回（之後用 request.json 的 collect 取回）：", pending)


if __name__ == "__main__":
    main()
