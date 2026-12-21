"""個股模型說明文字的共用修正（不改數值）。建置腳本存檔前、每週換價 hook 之前呼叫：

    import text_fix; text_fix.apply(wb, os.path.dirname(os.path.abspath(__file__)))

做三件事（Gemini G-A01R2 第 12–17 批共同類型，2026-12-21）：
1. 歷史版本列凍結：讀 <公司>/frozen_readme.json，把 README 指定列（以版本字首核對）換成當時成品的靜態文字。
   原因：px1120 等換價後處理把「→ 新值」寫成活公式，每週換價後歷史紀錄的數字與日期跟著變。
   frozen_readme.json 的文字取自該版首次提交的成品快取值（git 歷史），不手寫。
   "clear" 列出與另一列完全重複、且 html.json 未引用的歷史列，清空。
2. 情境 B 顆數係數：說明文字寫死的「×0.8／×0.85」改讀 um28_B／um29_B（Siliconomics 現行值）。
3. 逐格文字替換：讀 <公司>/text_fix.json 的 replace 清單（sheet、old、new；可加 cell 限定），
   靜態字串直接替換；公式字串只換字串常數內的文字。
"""
import json
import os
import re

# 只認「2028／2029 情境 B 係數」的寫法：「2028…×0.8」「2029…×0.85」（前 12 字內有年份），或「顆數 0.8／0.85」；
# AMD 等個股自己的 ×0.8 係數（前面沒有 2028）不動
P28 = re.compile(r"(2028[^×；。]{0,12})×0\.8(?![0-9])")
P29 = re.compile(r"(2029[^×；。]{0,12})×0\.85(?![0-9])")
P_PAIR = re.compile(r"(顆數 ?[（(]?[^0-9]{0,4})0\.8／0\.85(?![0-9])")


def _lit(s):
    """把一段純文字轉成公式字串常數串接（每段 ≤120 字，Excel 字串常數上限 255）。"""
    s = s.replace('"', '""')
    return "&".join('"' + s[i:i + 120] + '"' for i in range(0, len(s), 120)) if s else '""'


def _mark(v):
    if not (P_PAIR.search(v) or (P28.search(v) and P29.search(v))):   # 單獨一個 ×0.8 不動（可能是別的係數）
        return v
    t = P_PAIR.sub(lambda m: m.group(1) + "\x01／\x02", v)
    t = P29.sub(lambda m: m.group(1) + "×\x02", t)
    t = P28.sub(lambda m: m.group(1) + "×\x01", t)
    return t


def _um_static(v, n28="um28_B", n29="um29_B"):
    t = _mark(v)
    if "\x01" not in t and "\x02" not in t:
        return None
    out = []
    for p in re.split("([\x01\x02])", t):
        if p == "\x01":
            out.append(f'TEXT({n28},"0.00")')
        elif p == "\x02":
            out.append(f'TEXT({n29},"0.00")')
        elif p:
            out.append(_lit(p))
    return "=" + "&".join(out)


def _um_formula(v, n28="um28_B", n29="um29_B"):
    t = _mark(v)
    if "\x01" not in t and "\x02" not in t:
        return None
    return t.replace("\x01", f'"&TEXT({n28},"0.00")&"').replace("\x02", f'"&TEXT({n29},"0.00")&"')


TOK = re.compile("⟦(.*?)⟧")


def _to_formula(t):
    out = []
    pos = 0
    for m in TOK.finditer(t):
        if m.start() > pos:
            out.append(_lit(t[pos:m.start()]))
        out.append(m.group(1)); pos = m.end()
    if pos < len(t):
        out.append(_lit(t[pos:]))
    return "=" + "&".join(out)


def _tok_in_formula(new):
    """公式格內的替換：⟦公式⟧ 換成 "&公式&"（在字串常數中斷開）。"""
    return TOK.sub(lambda m: '"&' + m.group(1).replace('""', '"') + '&"', new)


def _replace_in_formula(v, old, new):
    # 只換雙引號字串常數內的文字
    def rep(m):
        s = m.group(0)
        return s.replace(old, new)
    return re.sub(r'"(?:[^"]|"")*"', rep, v)


def apply(wb, here, um=True):
    n_frz = n_um = n_rep = 0
    miss = []   # 敏感度、協調另一側等中間建置沒有完整後處理，找不到屬正常；正式成品由重建比對與 check 程式把關
    fz = os.path.join(here, "frozen_readme.json")
    tf = os.path.join(here, "text_fix.json")
    if not os.path.exists(fz) and not os.path.exists(tf):   # 沒有設定檔的模型不做任何事（含係數文字）
        return "text_fix：無設定"
    if os.path.exists(fz):
        cfg = json.load(open(fz, encoding="utf-8"))
        rd = wb["README"]
        for ref, it in cfg.get("cells", {}).items():
            v = rd[ref].value
            if isinstance(v, str) and (v.startswith(it["prefix"]) or v.startswith('="' + it["prefix"])):
                rd[ref].value = it["text"]; n_frz += 1
            else:
                miss.append(f"README!{ref} 字首不符")
        for ref, prefix in cfg.get("clear", {}).items():
            v = rd[ref].value
            if isinstance(v, str) and v.startswith('="' + prefix):   # 只清活公式列（換價誤改的重複列），靜態列不動
                rd[ref].value = None; n_frz += 1
            else:
                miss.append(f"README!{ref} 清空字首不符")
    reps = json.load(open(tf, encoding="utf-8")).get("replace", []) if os.path.exists(tf) else []
    for it in reps:
        if it["sheet"] not in wb.sheetnames:   # 中間版（敏感度、分段建置）可能還沒有該頁
            miss.append(f"{it['sheet']} 頁不存在"); continue
        ws = wb[it["sheet"]]
        cells = [ws[it["cell"]]] if it.get("cell") else [c for row in ws.iter_rows() for c in row]
        hit = 0
        for c in cells:
            v = c.value
            if not isinstance(v, str) or it["old"] not in v:
                continue
            if it.get("raw"):   # 直接替換公式原文（old／new 都是公式片段）
                c.value = v.replace(it["old"], it["new"])
            elif v.startswith("="):
                c.value = _replace_in_formula(v, it["old"], _tok_in_formula(it["new"]))
            elif TOK.search(it["new"]):   # 新文字含 ⟦公式⟧：整格改成公式
                c.value = _to_formula(v.replace(it["old"], it["new"]))
            else:
                c.value = v.replace(it["old"], it["new"])
            hit += 1
        if hit == 0 and not it.get("optional"):
            miss.append(f"{it['sheet']} 找不到「{it['old'][:20]}」")
        n_rep += hit
    nm = next(((a, b) for a, b in (("um28_B", "um29_B"), ("uc28_B", "uc29_B")) if a in wb.defined_names and b in wb.defined_names), None)
    if um and nm:
        for ws in wb:
            for row in ws.iter_rows():
                for c in row:
                    v = c.value
                    if not isinstance(v, str):
                        continue
                    nv = _um_formula(v, *nm) if v.startswith("=") else _um_static(v, *nm)
                    if nv and nv != v:
                        c.value = nv; n_um += 1
    return f"text_fix：凍結 {n_frz}、係數 {n_um}、替換 {n_rep}" + (f"；未套用 {len(miss)}：" + "、".join(miss[:5]) if miss else "")
