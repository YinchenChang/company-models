"""Alphabet、Meta 閱讀頁 v2.2 共用的替換清單（2026-12-25）。版面與計算沿用 hyper.py 的 build；本檔不改 hyper.py，
而是取其原始碼逐條替換（每條都檢查出現次數，hyper.py 改版對不上時直接報錯）。兩家各自的文字放在 alphabet.py、meta.py 的 CFG：
  hook    build 算完數字後呼叫，回傳 dict（banner、obs、sotp_txt、eps_txt、rev4、recon_txt、gate_txt、pend），文字裡的數字一律由登錄過的值組字。"""
import inspect
import hyper

PATCH = [
    ('N("橫幅", "現價（模型用）", "Val", f"B{jp}")', 'N("橫幅", "現價", "Val", f"B{jp}")', 1),
    ('f"個股閱讀頁 v2.0（從底層資料重做）｜模型 {ver}', 'f"個股閱讀頁 v1.0（從底層資料重做）｜模型 {ver}', 1),   # fix_finish.py 會換成 fix_notes 的版本
    ('AI 那一塊模型另外算（用自身的現金流折現，見模型估值頁）。', '{hk["sotp_txt"]}', 1),
    ('；兩法各半是 {spct(up)}，{rate}。只看現金流折現、', '；兩法各半是 {spct(up)}，{rate}。只看現金流折現、', 1),
    ('。只看現金流折現是{rating(U(tp_dcf))}，只看分部加總是{rating(U(tp_sotp))}。"', '。<b>兩種方法不一致：</b>只看現金流折現是{rating(U(tp_dcf))}，只看分部加總是{rating(U(tp_sotp))}；本模型沒有相對倍數調整這一步。"', 1),
    ('。" + c["limits"][2] if "每股盈餘" in c["limits"][2] else "美國一般公認會計原則（GAAP）稀釋每股盈餘（財報口徑，不含自用 AI 的影子效益）。"', '。" + hk["eps_txt"]', 1),
    ('f"現價隱含的企業價值是基準情境現金流折現的 <b>{fmt(ev_x, 2)} 倍</b>。三選一：', 'hk["rev4"] + f"現價隱含的企業價值是基準情境現金流折現的 <b>{fmt(ev_x, 2)} 倍</b>。三選一：', 1),
    ('由 {pct(mm_, 1)} 升到 <b>{pct(im, 1)}</b>', '由 {pct(mm_, 1)} 變成 <b>{pct(im, 1)}</b>', 1),
    ('或折現率由 {pct(wacc, 1)} 降到 {pct(iw, 1)}', '或折現率由 {pct(wacc, 1)} 變成 {pct(iw, 1)}', 1),
    ('"共識的來源與日期見模型對帳頁；', 'hk["recon_txt"] + "共識的來源與日期見模型對帳頁；', 1),
    ('"收支關卡＝模型期間首年起五年', 'hk["gate_txt"] + "收支關卡＝模型期間首年起五年', 1),
    ('f"<b>自用 AI 的價值。</b>基準假設價值中性；只計成本是 {fmt(tp_r1, 0)} {UN}（{rating(U(tp_r1))}）。這是判斷題，尚未決定。預設：維持。",', '*hk["pend"],', 1),
    ('判斷題；只計成本時目標價 {fmt(tp_r1, 0)} {UN}"', '既定的主值設定，沒有公司數據佐證；拿掉它目標價 {fmt(tp_r1, 0)} {UN}（{rating(U(tp_r1))}）"', 1),
    ('"<b>每季可觀察</b>：季報的雲端營收與利益率、資本支出指引、自由現金流。"', 'f"<b>每季可觀察</b>：{c[\'watch\']}"', 1),
    ('    # ───────── 1 命題 ─────────', '    hk = c["hook"]({**globals(), **locals()})\n    # ───────── 1 命題 ─────────', 1),
]


def build(cfg, argv):
    src = inspect.getsource(hyper.build)
    for a, b, n in PATCH:
        assert src.count(a) == n, (src.count(a), a[:80])
        src = src.replace(a, b)
    # 橫幅與重點觀察整段換掉
    i, j = src.index("    banner = (f\"<p>{P} 現價"), src.index("    assert textlen(banner) <= 200")
    src = src[:i] + "    banner = c[\"banner\"]({**globals(), **locals()})\n" + src[j:]
    i, j = src.index("    obs = [f\"<b>評等："), src.index("    assert len(obs) <= 5")
    src = src[:i] + "    obs = c[\"obs\"]({**globals(), **locals()})\n" + src[j:]
    src = src.replace("def build(key, argv):", "def build_gm(key, argv):", 1)
    exec(compile(src, hyper.__file__ + "（googmeta.py 替換版）", "exec"), hyper.__dict__)
    hyper.CFG["gm"] = cfg
    hyper.__dict__["build_gm"]("gm", argv)


def edge(x):
    """跨檔規則 (16)：合理的另一種讀法會跨評等時，頁首第一段直接寫明兩個評等都站得住。"""
    f, a = x["fmt"], x["rating"](x["U"](x["tp_r1"]))
    return "" if a == x["rate"] else f"<b>在門檻上，{x['rate']}與{a}都站得住，不宜單獨作為方向依據：拿掉自用 AI 的價值是 {f(x['tp_r1'], 0)}，{a}。</b>"


def banner(x):
    f, u, rt, sp = x["fmt"], x["U"], x["rating"], x["spct"]
    return (f"<p>{x['P']} 現價 {f(x['px'], 2)} 美元（{x['px_date'][5:]} 收盤），加權目標價 <b>{f(x['tp'], 0)} 美元（{sp(x['up'])}）</b>，{x['rate']}。" + edge(x) +
            f"兩種方法不一致：現金流折現 {f(x['tp_dcf'], 0)}（{rt(u(x['tp_dcf']))}）、分部加總 {f(x['tp_sotp'], 0)}（{rt(u(x['tp_sotp']))}）。"
            + x["c"]["head"](x) + "</p>")


def finish(out, repl):
    t = open(out, encoding="utf-8").read()
    for a, b in repl:
        assert a in t, a
        t = t.replace(a, b)
    open(out, "w", encoding="utf-8").write(t)
