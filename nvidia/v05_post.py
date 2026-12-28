# v0.5（2026-12-28）：同業比較法的倍數改用「與同業相同」（相對倍數係數 1；tools/data/rel_mult_override.csv），每股盈餘維持模型基準。
# 係數與敏感度案例在 tools/relative_multiple.py、v035_post.py、v037_post.py、w3_post.py 改；本檔只改其餘說明公式的文字並追加沿革列，不改任何數值格。
import json, os
from openpyxl.styles import Alignment, Font, PatternFill

PX_G = '"+0.0%;-0.0%"'
HIST = "(tp_w_dcf*Val!$B$23+(1-tp_w_dcf)*Val!$B$36*rm_hist)"
BACK = f'若加回過去十年相對同業的溢價（"&TEXT(rm_hist,"0.00")&" 倍），加權目標價是 "&TEXT({HIST},"0.00")&"（"&TEXT({HIST}/px-1,{PX_G})&"）'
OWNER = "Andy 2026-12-28 決定"

# （工作表, 儲存格文字開頭, 要換掉的片段：從 a 開始到 b 之前, 新片段）
SPANS = [
    ("README", '="重點觀察 1：', "（本公司 10 年前瞻倍數中位數 ÷ 同業的中位數", '；Comparable 單獨（市場主流同業法、未調整）為 ',
     f'（與同業相同，{OWNER}）；{BACK}'),
    ("README", '="重點 1：', "Comparable 用相對倍數調整後的 ", "不是盈餘：本模型",
     f'Comparable 是 "&TEXT(tp_comp_adj,"0.00")&"：同業前瞻本益比中位數 "&TEXT(Val!B33,"0.0")&" 倍（與同業相同，{OWNER}）× 12 個月後前瞻 EPS；{BACK}。主因是倍數，'),
    ("README", '="現價是低估，還是見頂前的折價？', "的上檔來自 Comparable 的相對倍數調整：", None,
     f'的上檔來自 Comparable 用和同業相同的倍數：現價的倍數低於同業。{BACK}。"'),
]
PLAIN = [
    ("README", "相對倍數調整（10 年比值）：", "NVIDIA 對同業前瞻倍數比", "模型採用 1（與同業相同），十年比值只作對照；NVIDIA 對同業前瞻倍數比"),
    ("Val", "0.5 相對倍數調整（", "放在本頁最後以免位移既有儲存格）", f"放在本頁最後以免位移既有儲存格）。{OWNER}：NVIDIA 的係數改用 1（與同業相同），十年比值照列、只作對照"),
]
NOTE = ("v0.5（2026-12-28）：同業比較法的倍數改用「與同業相同」（相對倍數係數 1.77 → 1），每股盈餘維持模型基準（Andy 2026-12-28 決定）。"
        "背景：最近一年 NVIDIA 的本益比已低於同業，十年溢價能不能回來沒有證據；原本的強力買進全靠這項溢價。"
        "營運假設、DCF 都沒有改。十年比值照列在 Val 第 0.5 節，敏感度頁列出倍數比不同時的目標價；執行長異動的「溢價保留 50%」一案移除（基準已無溢價可失去）。"
        "只適用 NVIDIA，其他個股仍照十年比值。前後數字見 nvidia/README.md。")


# 占比下降的試算（Andy 2026-12-28：不放進盈餘，只列為風險）。顆數比例都是 Assumed；sens_nvidia.py 整本重建後寫入 sens.json 的 "share"
SHARE_CASES = [
    ("slow", "NVIDIA 占比緩降：2028、2029 年顆數比基準少 7%、13%", "_nvshare=0.93/0.87"),
    ("fast", "NVIDIA 占比快速下降：2028、2029 年顆數比基準少 20%、30%", "_nvshare=0.8/0.7"),
]


def _share_block(wb, here):
    """Sens 頁末追加占比下降試算（整本重算快照；讀現價重算上檔與評等）。"""
    SE = wb["Sens"]
    p = os.path.join(here, "sens.json")
    S = (json.load(open(p, encoding="utf-8")) if os.path.exists(p) else {}).get("share") or {}
    r = SE.max_row + 3
    SE.cell(r, 1, "NVIDIA 占比下降的試算（v0.5；只作風險，不進基準）").font = Font(bold=True); r += 1
    SE.cell(r, 1, "三情境的 NVIDIA 顆數同乘下列比例，售價不變，倍數比 1（與同業相同）；整本重建快照（nvidia/sens_nvidia.py → sens.json 的 share）。顆數比例都是 Assumed。"); r += 1
    for j, h in enumerate(["案例", "加權目標價", "相對現價", "DCF 目標價", "同業比較目標價", "評等"], 1):
        c = SE.cell(r, j, h); c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="DDEBF7")
    r += 1
    for k, name, _ in SHARE_CASES:
        d = S.get(k)
        SE.cell(r, 1, name)
        if d:
            SE.cell(r, 2, d["tp"]).number_format = "#,##0.00"; SE.cell(r, 3, f"=B{r}/px-1").number_format = "+0.0%;-0.0%"
            SE.cell(r, 4, d["dcf"]).number_format = "#,##0.00"; SE.cell(r, 5, d["comp"]).number_format = "#,##0.00"
            SE.cell(r, 6, f'=IF(C{r}>0.5,"強力買進",IF(C{r}>0.25,"買進",IF(C{r}>=-0.25,"中立",IF(C{r}>=-0.5,"放空","強力放空"))))')
        r += 1


def _find(ws, head):
    hit = [c for row in ws.iter_rows(max_col=1) for c in row if isinstance(c.value, str) and c.value.startswith(head)]
    assert hit, (ws.title, head)
    return hit


def apply(wb, here):
    _share_block(wb, here)
    n = 0
    for sheet, head, a, b, new in SPANS:
        for c in _find(wb[sheet], head):
            i = c.value.index(a); j = len(c.value) if b is None else c.value.index(b, i)
            c.value = c.value[:i] + new + c.value[j:]; n += 1
    for sheet, head, old, new in PLAIN:
        for c in _find(wb[sheet], head):
            assert old in c.value, (sheet, head)
            c.value = c.value.replace(old, new, 1); n += 1
    RD = wb["README"]
    r = RD.max_row + 1
    RD.cell(r, 1, NOTE).alignment = Alignment(wrap_text=True, vertical="top")
    return f"v05_post：改 {n} 格說明文字；沿革追加 README!A{r}"
