# 由 build_celestica.py 的列號對照（rowmap.json）產生 html.json（列號隨模型變動，勿手改 html.json）。
# 用法：python3 celestica/gen_html_json.py <rowmap.json> celestica/html.json [成品 xlsx（加 Coord 兩讀數）]
import json, sys
RM = json.load(open(sys.argv[1], encoding="utf-8"))
PR, SR, ISR, VR, RV, RCR, PC = RM["PR"], RM["SR"], RM["ISR"], RM["VR"], RM["RV"], RM["RCR"], RM["PC"]
C0, C1 = PC["2025"], PC["2032"]
ISH = RM["ISH"]
seg = lambda s, k: f"@PL!{PC['2026']}{SR[s][k]}:{PC['2029']}{SR[s][k]}"
cfg = {
 "company": "Celestica", "ticker": "CLS", "thesis": "@README!A3",
 "question": "超大規模業者自研 ASIC 與白牌交換器的出貨量與 Celestica 的份額能否持續，利益率能否守住；Siliconomics 的量是否支持現價",
 "scenarios": [{"key": "A", "name": "情境 A（樂觀：2027 年超過指引、份額續升）"}, {"key": "B", "name": "情境 B（基準）"}, {"key": "C", "name": "情境 C（保守）"}],
 "wide_text": True,
 "hero": {"rec": f"@Val!B{VR['rate']}", "tiles": [[f"@Val!A{VR['tp']}", f"@Val!B{VR['tp']}|n2", ["上檔空間 ", f"@Val!B{VR['up']}|sp1"]],
                                                    [f"@Val!A{VR['comp']}", f"@Val!B{VR['comp']}|n2", ["上檔空間 ", f"@Val!B{VR['up_comp']}|sp1"]]],
          "note": ["@README!A1"]},
 "sections": [
  {"id": "thesis", "title": "命題與核心問題", "blocks": [
    {"type": "list", "ordered": True, "items": ["@README!A3", "@README!A4", "@README!A5"]},
    {"type": "h3", "text": "重點觀察"},
    {"type": "list", "ordered": False, "items": [f"@README!A{r}" for r in range(7, 12)]}]},
  {"id": "drivers", "title": "驅動因子：AI 交換器、客製 ASIC 運算平台、儲存與 ATS", "blocks": [
    {"type": "note", "parts": ["@PL!A2"]},
    {"type": "table", "caption": "情境 B 推導（十億美元除另註）", "head": ["項目"] + [f"@PL!{PC[str(y)]}4" for y in range(2027, 2033)],
     "rowgen": {"sheet": "PL", "rows": f"{PR['B']['cyv']}-{PR['B']['ai_sh']}", "cols": ["A"] + [PC[str(y)] for y in range(2027, 2033)], "fmts": [""] + ["n2"] * 6,
                "row_fmt": {**{str(PR["B"][k]): {PC[str(y)]: "p2" for y in range(2027, 2033)} for k in ("swi",)}, **{str(PR["B"][k]): {PC[str(y)]: "n3" for y in range(2027, 2033)} for k in ("swk", "cpk")}, **{str(PR["B"][k]): {PC[str(y)]: "p1" for y in range(2027, 2033)} for k in ("shsw", "shas", "rev_g", "ai_sh")}}}}]},
  {"id": "pl", "title": "三情境損益與標準損益表", "blocks": [
    {"type": "note", "parts": ["@PL!A1"]},
    {"type": "table", "caption": "三情境摘要（營收、分部、營業利益率、EPS）", "head": ["項目"] + [f"@PL!{PC[str(y)]}4" for y in range(2025, 2033)],
     "rowgen": {"sheet": "PL", "rows": f"{SR['A']['rev'] - 1}-{SR['C']['eps_adj']}", "cols": ["A"] + [PC[str(y)] for y in range(2025, 2033)], "fmts": [""] + ["n2"] * 8,
                "row_fmt": {str(SR[s][k]): {PC[str(y)]: "p1" for y in range(2025, 2033)} for s in "ABC" for k in ("ai_sh", "opm_adj", "opm")}}},
    {"type": "pl", "years": f"@PL!{PC['2025']}4:{PC['2032']}4", "metrics": [
        {"name": "營收（十億美元）", "fmt": "n1", "rows": {s: f"@PL!{PC['2025']}{SR[s]['rev']}:{PC['2032']}{SR[s]['rev']}" for s in "ABC"}, "chart": True},
        {"name": "調整後 EPS（美元）", "fmt": "n2", "rows": {s: f"@PL!{PC['2025']}{SR[s]['eps_adj']}:{PC['2032']}{SR[s]['eps_adj']}" for s in "ABC"}, "chart": True}]},
    {"type": "table", "caption": "標準損益表（US GAAP；情境 B）", "head": ["項目"] + [f"@PL!{c}{ISH}" for c in "CDEFGHIJ"],
     "rowgen": {"sheet": "PL", "rows": f"{ISR['營收']}-{ISR['EPS（稀釋）']}", "cols": ["A"] + list("CDEFGHIJ"), "fmts": [""] + ["n2"] * 8,
                "row_fmt": {str(ISR[k]): {c: "p1" for c in "CDEFGHIJ"} for k in ("營業利益率",)}}}]},
  {"id": "valuation", "title": "估值", "blocks": [
    {"type": "bars", "title": "目標價與現價（美元；豎線＝現價）", "fmt": "n2",
     "items": [{"label": f"@Val!A{VR[k]}", "value": f"@Val!B{VR[k]}", "series": sr} for k, sr in (("dcf_tp", 1), ("comp_adj", 2), ("tp", 0))],
     "ref": {"label": f"@Val!A{VR['px']}", "value": f"@Val!B{VR['px']}"}},
    {"type": "note", "parts": ["@Val!A1"]}, {"type": "note", "parts": ["@Val!A2"]},
    {"type": "kv", "items": [[f"@Val!A{VR[k]}", f"@Val!B{VR[k]}|p2"] for k in ("ke", "kdat", "wacc", "ronic", "g")]},
    {"type": "table", "caption": "DCF 彙總（三情境）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rowgen": {"sheet": "Val", "rows": f"{VR['pv']}-{VR['tvsh']}", "cols": ["A", "B", "C", "D"], "fmts": ["", "n2", "n2", "n2"], "row_fmt": {str(VR["tvsh"]): {c: "p1" for c in "BCD"}, str(VR["sh"]): {c: "n3" for c in "BCD"}}}},
    {"type": "table", "caption": "Comparable 與結論", "head": ["項目", "數值"],
     "rowgen": {"sheet": "Val", "rows": f"{VR['peer_med']}-{VR['comp']},{VR['own10']}-{VR['comp_adj']},{VR['tp']}-{VR['gate']}", "cols": ["A", "B"], "fmts": ["", "n2"],
                "row_fmt": {str(VR[k]): {"B": "sp1"} for k in ("up", "up_comp")} | {str(VR[k]): {"B": "n3"} for k in ("rm", "rmraw")}}},
    {"type": "table", "caption": "反向 DCF（情境 B）", "head": ["項目", "數值"],
     "rowgen": {"sheet": "RevDCF", "rows": f"{RV['px']}-{RV['iev']}", "cols": ["A", "B"], "fmts": ["", "n2"],
                "row_fmt": {str(RV[k]): {"B": "p2"} for k in ("wacc", "iw")} | {str(RV[k]): {"B": "p1"} for k in ("mm", "im")} | {str(RV[k]): {"B": "n3"} for k in ("ir", "iev", "iwchk")}}}]},
  {"id": "recon", "title": "對帳：公司指引與共識", "blocks": [
    {"type": "note", "parts": ["@Recon!A1"]},
    {"type": "table", "caption": "模型（情境 B）對公司指引與共識", "head": ["項目", "對照值", "模型", "差距"],
     "rowgen": {"sheet": "Recon", "rows": f"{min(v for k, v in RCR.items() if k not in ('asm28', 'swm28', 'rev28'))}-{max(v for k, v in RCR.items() if k not in ('asm28', 'swm28', 'rev28'))}", "cols": ["A", "B", "E", "F"], "fmts": ["", "n2", "n2", "sp1"]}}]},
  {"id": "sens", "title": "敏感度", "blocks": [
    {"type": "note", "parts": ["@Sens!A1"]}, {"type": "note", "parts": ["@Sens!A2"]},
    {"type": "table", "caption": "加權目標價相對基準（依影響排序）", "head": ["項目", "低案", "高案"],
     "rowgen": {"sheet": "Sens", "rows": f"{RM['H0'] + 2}-{RM['H0'] + 21}", "cols": ["A", "B", "C"], "fmts": ["", "sp1", "sp1"]}},
    {"type": "table", "collapse": True, "summary": "展開：全部案例", "head": ["案例", "加權目標價", "相對基準", "投資建議"],
     "rowgen": {"sheet": "Sens", "rows": f"{RM['SE_ROWS'][0]}-{RM['SE_END']}", "cols": ["A", "C", "D", "G"], "fmts": ["", "n2", "sp1", ""]}}]},
  {"id": "status", "title": "資料狀態", "blocks": [
    {"type": "kv", "items": [["模型版本", ["$version", "（", "$date", "）"]], ["來源 xlsx", "$xlsx"], ["來源 xlsx 的雜湊指紋", "$sha"]]},
    {"type": "list", "items": [f"@Coord!A{r}" for r in RM["CO_ROWS"][1:]]},
    {"type": "h3", "text": "決策紀錄"},
    {"type": "list", "items": [f"@README!A{r}" for r in range(13, 18)]}]}]}
# 三層協調 C4（tools/coord/）：橫幅加另一側讀數目標價一格與揭露句、估值章開頭加兩讀數表與長條圖（讀成品 xlsx 的 Coord 頁）
if len(sys.argv) > 3:
    import os
    sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools", "coord"))
    import coord as COORD  # noqa: E402
    assert COORD.inject_html(cfg, sys.argv[3]), "成品 xlsx 沒有 Coord 兩讀數表"
json.dump(cfg, open(sys.argv[2], "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("html.json 寫出")
