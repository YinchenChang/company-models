"""Meta 個股閱讀頁 v2.0（任務 C14，2026-12-19；從底層資料重做；重點優先、明細收合）。
版面與計算沿用 hyper.py（雲端大廠：Amazon、Microsoft、Alphabet）的 build，本檔只放 Meta 的設定、評等改用最新收盤的替換（PATCH）與少數用語替換，不改 hyper.py。
Meta 的 AI 算力全部自用，模型沒有「AI 營收」子列；hyper.py 圖 6、表 1 寫「AI 那一塊」的位置改放廣告（公司揭露的營收線），並在文字上註明。
用法（在 company-models 根目錄）：python3 markets/stock_pages/src/meta.py 輸出.html 清單.json"""
import sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import hyper
from bk import K


class MetaK(K):
    """Meta 活頁簿個別列名和 hyper.py 預期的寫法不同：只在找列時換成 Meta 的寫法（數值照讀，不換算）。"""
    ALIAS = {("RevDCF", "EV 需放大為模型的倍數"): "現價所需 EV 為模型的倍數"}

    def r(self, sheet, label, *a, **kw):
        return super().r(sheet, self.ALIAS.get((sheet, label), label), *a, **kw)


hyper.K = MetaK


def recon_meta(k):
    """Recon 合併層：模型基準（D 欄＝情境 B）對共識（F 欄）。"""
    out = []
    for nm, lab, yr in (("2027 年營收", "營收", "FY2027"), ("2027 年每股盈餘（GAAP）", "EPS（GAAP）", "FY2027"), ("2027 年資本支出", "資本支出（本模型含融資租賃本金）", "FY2027"), ("2028 年每股盈餘（GAAP）", "EPS（GAAP）", "FY2028")):
        j = next(i for i in sorted(k.idx["Recon"]) if str(k.idx["Recon"][i].get("A", "")).strip() == lab and k.idx["Recon"][i].get("B") == yr)
        out.append((nm, k.N("表6", f"{nm} 模型基準", "Recon", f"D{j}"), k.N("表6", f"{nm} 共識", "Recon", f"F{j}")))
    return out


CFG = dict(P="Meta", glob="meta/dist/*Meta個股模型_v*.xlsx", code="META", title="Meta Platforms（META）", fy=False, eps_lab="EPS（GAAP 稀釋", sens=("D", "E"),
           tpS="情境目標價（A／B／C；DCF 與分部加總加權）", dcfS="DCF 情境價值推到 12 個月後（主值）", sotpS="分部加總每股價值（主值", term="DCF 終值占 EV（A／B／C）", wts=("In", "情境權重 {}", "B", "E"), wacc="WACC（＋wacc_adj",
           r1=("Val", "讀法 1（自用 AI 只計成本）：目標價", "B"), vol=[("量：2028 年新增 AI 容量 ×0.8", "FY2028 新增 MW ÷ FY2027：低"), ("量：2028 年新增 AI 容量 ×1.2", "FY2028 新增 MW ÷ FY2027：高"), ("量：2027–2028 年建置減半（融資受限）", "融資受限：建置延後")],
           seg_sheet="PL", seg=[("廣告", "Advertising"), ("其他營收", "Other revenue"), ("Reality Labs", "Reality Labs")], ai=("廣告", "Advertising"),
           ocf="營運現金流", capex="資本支出合計", recon=recon_meta,
           biz="Meta 的 AI 算力全部自用（廣告推薦、排序與生成式 AI），沒有對外出租；問題是廣告現金流撐不撐得住大幅增加的資本支出，以及自用算力帶來的廣告變現能不能賺回資金成本",
           seg_note="廣告、其他營收（Family of Apps）與 Reality Labs 是公司揭露的營收線；模型沒有 AI 營收子列，AI 的效益反映在廣告的曝光數與每則價格。",
           inval="廣告的曝光數與每則價格年增、資本支出指引（含融資租賃）、自用 AI 帶來的廣告變現能否覆蓋折舊與資金成本、Reality Labs 的虧損。",
           limits=["自用 AI 的價值是判斷（基準假設自用算力的效益剛好等於持有成本，即價值中性）；只計成本時目標價低很多。",
                   "自用 AI 的在役容量讀 Wattonomics 上線時程，每 MW 持有成本讀 Tokenomics；兩者都是本專案上層模型的推估。",
                   "2026 年每股盈餘含一次性項目（法律費用、遣散與稅務利益），評價口徑另排除；表 5 與圖 5 是財報口徑。"])

REPL = [("AI 那一塊多大？", "廣告那一塊多大？"),
        ("模型推估（命題子列）；占合併營收", "公司揭露的營收線（模型沒有 AI 營收子列）；占合併營收"),
        ("<b>每季可觀察</b>：季報的雲端營收與利益率、資本支出指引、自由現金流。", "<b>每季可觀察</b>：季報的廣告曝光數與每則價格年增、資本支出指引、自由現金流。"),
        ("資本支出占營運現金流的比率、雲端營收成長與營業利益率、自用 AI 有沒有帶來可辨認的營收（廣告、訂閱）。", "資本支出占營運現金流的比率、廣告的曝光數與每則價格年增、自用 AI 有沒有帶來可辨認的廣告變現。"),
        ("雲端大廠的「量」是自己的 AI 容量與資本支出；本頁的歸納：關鍵在這些投資能不能賺回資金成本。", "Meta 的「量」是自己的 AI 容量與資本支出；本頁的歸納：關鍵在這些投資能不能由廣告賺回資金成本。")]

# 評等改用最新收盤（任務 R2，2026-12-19；與 AI 算力地圖 valuation 一致）：hyper.build 以模型用現價為分母，而 Meta 模型股價停在 11-20。
# 不改 hyper.py：取 hyper.build 原始碼逐條替換（每條都檢查出現次數，hyper.py 改版對不上時直接報錯），在 hyper 的命名空間另定義 build_meta。
# 替換後：評等、評等邊界、圖 1、圖 1b、圖 2、表 2、本益比與各「相對…」欄都用最新收盤 pxL；模型用現價 px 只留在附註、反向 DCF 與資料狀態。
PATCH = [
    ("""    U = lambda v: v / px - 1
    up = calc("橫幅", "上檔（對模型用現價）", U(tp), "加權目標價 ÷ 現價 − 1")
    rate = rating(up)
    assert rate == S("橫幅", "模型投資建議", "Val", f"B{r('Val', '投資建議', exact=True)}")
    if px2:
        up2 = calc("橫幅", "上檔（對最新收盤）", tp / px2 - 1, "加權目標價 ÷ 最新收盤 − 1"); rate2 = rating(up2)
""", """    pxL, pxL_date = (px2, px2_date) if px2 else (px, px_date)   # 本頁評等的分母：最新收盤
    up_m = calc("橫幅", "上檔（對模型用現價）", tp / px - 1, "加權目標價 ÷ 模型用現價 − 1"); rate_m = rating(up_m)
    assert rate_m == S("橫幅", "模型投資建議", "Val", f"B{r('Val', '投資建議', exact=True)}")   # 模型自己的評等（模型用現價）
    U = lambda v: v / pxL - 1
    up = calc("橫幅", "上檔（對最新收盤）", U(tp), "加權目標價 ÷ 最新收盤 − 1") if px2 else up_m
    rate = rating(up)
""", 1),
    ('c_up = [calc("圖1", f"{nm} 上檔", U(v), "目標價 ÷ 現價 − 1")', 'c_up = [calc("圖1", f"{nm} 上檔", U(v), "目標價 ÷ 最新收盤 − 1")', 1),
    ('pe27 = calc("表1", f"現價 ÷ FY2027 每股盈餘（基準）", px / e[YE.index(2027)], "現價 ÷ PL 情境 B 每股盈餘")',
     'pe27 = calc("表1", f"最新收盤 ÷ FY2027 每股盈餘（基準）", pxL / e[YE.index(2027)], "最新收盤 ÷ PL 情境 B 每股盈餘")', 1),
    ('f"現價是基準情境 {yl(2027)}每股盈餘的 {fmt(pe27, 1)} 倍"', 'f"最新收盤是基準情境 {yl(2027)}每股盈餘的 {fmt(pe27, 1)} 倍"', 1),
    ('；現價是 {yl(2027)}每股盈餘的 {fmt(pe27, 1)} 倍。', '；最新收盤是 {yl(2027)}每股盈餘的 {fmt(pe27, 1)} 倍。', 1),
    ('ref=(px, f"現價 {fmt(px, 2)}")', 'ref=(pxL, f"最新收盤 {fmt(pxL, 2)}")', 3),
    ('table(["讀法", f"目標價（{UN}）", "相對現價", "照評等規則"]', 'table(["讀法", f"目標價（{UN}）", "相對最新收盤", "照評等規則"]', 1),
    ('f"長條顏色＝該讀法的評等（相對 {px_date} 收盤 {fmt(px, 2)} {UN}）。', 'f"長條顏色＝該讀法的評等（相對 {pxL_date} 收盤 {fmt(pxL, 2)} {UN}）。', 1),
    ('if px < _C else', 'if pxL < _C else', 1), ('if px < _B else', 'if pxL < _B else', 1), ('if px < _A else', 'if pxL < _A else', 1),
    ('sotp_side = "高於" if tp_sotp > px else "低於"', 'sotp_side = "高於" if tp_sotp > pxL else "低於"', 1),
    ('f"<b>現價 {fmt(px, 2)} {UN}{pos0}。</b>', 'f"<b>最新收盤 {fmt(pxL, 2)} {UN}（{pxL_date}）{pos0}。</b>', 1),
    ('長條顏色＝該數字對現價的評等。', '長條顏色＝該數字對最新收盤的評等。', 1),
    ('["相對現價"] + [spct(calc("表2", f"情境目標價相對現價 {s}", U(v), "情境目標價 ÷ 現價 − 1"))', '["相對最新收盤"] + [spct(calc("表2", f"情境目標價相對最新收盤 {s}", U(v), "情境目標價 ÷ 最新收盤 − 1"))', 1),
    ('"四個目標價對現價。"', '"四個目標價對最新收盤。"', 1),
    ('"四個目標價對現價，各在哪裡？"', '"四個目標價對最新收盤，各在哪裡？"', 1),
    ('px * (1 + upper[1]) / tp - 1, "現價 ×（1＋門檻）÷ 加權目標價 − 1")', 'pxL * (1 + upper[1]) / tp - 1, "最新收盤 ×（1＋門檻）÷ 加權目標價 − 1")', 1),
    ('px * (1 + thr_lo) / tp - 1, "現價 ×（1＋門檻）÷ 加權目標價 − 1")', 'pxL * (1 + thr_lo) / tp - 1, "最新收盤 ×（1＋門檻）÷ 加權目標價 − 1")', 1),
    ('{fmt(px * (1 + upper[1]), 0)}', '{fmt(pxL * (1 + upper[1]), 0)}', 1),
    ('{fmt(px * (1 + thr_lo), 0)}', '{fmt(pxL * (1 + thr_lo), 0)}', 1),
    ('f"現價隱含的企業價值是基準情境現金流折現的', 'f"模型現價日（{px_date}，{fmt(px, 2)} {UN}）的股價隱含的企業價值是基準情境現金流折現的', 1),
    ('table(["要成立的條件（一次只改一項）", "模型基準", "現價隱含"]', 'table(["要成立的條件（一次只改一項）", "模型基準", "模型現價日股價隱含"]', 1),
    ('(f"；最新收盤（{px2_date}）{fmt(px2, 2)} {UN}，只換分母的上檔 {spct(up2)}（目標價未隨新股價重算；上次換價時目標價與股價同步變動）。" if px2 else "。")',
     '(f"；本頁評等用最新收盤（{px2_date}）{fmt(px2, 2)} {UN}，上檔 {spct(up)}；目標價沒有隨新股價重算。" if px2 else "。")', 1),
    ("""    banner = (f"<p>{P} 現價 {fmt(px, 2)} {UN}（{px_date}" + (f"；最新 {fmt(px2, 2)}" if px2 else "") + f"），模型加權目標價 <b>{fmt(tp, 0)} {UN}（{spct(up)}）</b>，{rate}。現金流折現 {fmt(tp_dcf, 0)}、分部加總 {fmt(tp_sotp, 0)}。"
              + ("AI 容量建得快或慢都不改變評等。" if vol_same else "AI 容量的新增速度會影響評等。") + (f"只把分母換成最新收盤是 {spct(up2)}（目標價未隨新股價重算，不構成評等變更）。" if px2 and rate2 != rate else "") + f"{gate_span} 自由現金流扣股利 {fmt(gate[1], 0)} {MU}。</p>")""",
     """    banner = (f"<p>{P} 最新收盤 {fmt(pxL, 2)} {UN}（{pxL_date}），模型加權目標價 <b>{fmt(tp, 0)} {UN}（{spct(up)}）</b>，{rate}。" + (f"模型股價停在 {px_date} 的 {fmt(px, 2)}，目標價未隨新股價重算。" if px2 else "") + f"現金流折現 {fmt(tp_dcf, 0)}、分部加總 {fmt(tp_sotp, 0)}。"
              + ("AI 容量建得快或慢都不改變評等。" if vol_same else "AI 容量的新增速度會影響評等。") + f"{gate_span} 自由現金流扣股利 {fmt(gate[1], 0)} {MU}。</p>")""", 1),
    ("""    obs = [f"<b>評等：{rate}。</b>加權目標價 {fmt(tp, 0)} {UN}，相對現價 {spct(up)}" + (f"；只把分母換成最新收盤 {fmt(px2, 2)} {UN}是 {spct(up2)}" + (f"（照門檻是{rate2}，但目標價是用舊股價與同業報價算的，沒有隨新股價重算，所以不構成評等變更）。" if rate2 != rate else "。") if px2 else "。") + edge_txt,""",
     """    obs = [f"<b>評等：{rate}。</b>加權目標價 {fmt(tp, 0)} {UN}，相對最新收盤 {spct(up)}" + (f"；模型用的 {px_date} 收盤 {fmt(px, 2)} {UN}時是 {spct(up_m)}（{rate_m}），目標價與同業報價沒有隨新股價重算。" if px2 else "。") + edge_txt,""", 1),
    ('{UN}，{sotp_side}現價。兩法各半得', '{UN}，{sotp_side}最新收盤。兩法各半得', 1),
    ('等效營業利益率由 {pct(mm_, 1)} 升到 <b>{pct(im, 1)}</b>', '等效營業利益率由 {pct(mm_, 1)} 變成 <b>{pct(im, 1)}</b>', 1),
    ('現價{pos0}，分部加總{sotp_side}現價；兩法各半是', '最新收盤{pos0}，分部加總{sotp_side}最新收盤；兩法各半是', 1),
    ('只看現金流折現、基準情境，現價要成立，', '只看現金流折現、基準情境，模型現價日的股價要成立，', 1),
    ("""("現價（模型用）", fmt(px, 2), UN, f"{px_date} 收盤" + (f"；最新 {fmt(px2, 2)}" if px2 else ""))""",
     """("最新收盤", fmt(pxL, 2), UN, f"{pxL_date}" + (f"；模型用 {px_date} 的 {fmt(px, 2)}" if px2 else ""))""", 1),
    ('"現金流折現相對現價", U(tp_dcf), "現金流折現目標價 ÷ 現價 − 1"', '"現金流折現相對最新收盤", U(tp_dcf), "現金流折現目標價 ÷ 最新收盤 − 1"', 1),
    ('"分部加總相對現價", U(tp_sotp), "分部加總目標價 ÷ 現價 − 1"', '"分部加總相對最新收盤", U(tp_sotp), "分部加總目標價 ÷ 最新收盤 − 1"', 1),
    ('｜現價日 {px_date}｜金額：美元', '｜最新收盤 {pxL_date}｜模型現價日 {px_date}｜金額：美元', 1),
]


def build_meta():
    import inspect
    src = inspect.getsource(hyper.build)
    for a, b, n in PATCH:
        assert src.count(a) == n, (src.count(a), a[:80])
        src = src.replace(a, b)
    src = src.replace("def build(key, argv):", "def build_meta(key, argv):", 1)
    exec(compile(src, hyper.__file__ + "（meta.py 替換版）", "exec"), hyper.__dict__)
    return hyper.__dict__["build_meta"]


if __name__ == "__main__":
    hyper.CFG["meta"] = CFG
    out = sys.argv[1]
    build_meta()("meta", ["meta.py", "meta", out, sys.argv[2]])
    t = open(out, encoding="utf-8").read()
    for a, b in REPL:
        assert a in t, a
        t = t.replace(a, b)
    open(out, "w", encoding="utf-8").write(t)
