# Cerebras v0.2（2026-12-25）後處理：Val 頁 0.8 節——(1) 同業營收倍數依毛利率差距打折的對照；(2) 只看單一方法各是什麼評等。
# 只新增列、不進目標價；主口徑（只用晶片同業、不打折）是既定口徑，兩種結果並列。版本文字 NOTE、SHORT 由 build_cbrs.py 交給 tools/ver_note.py。
from openpyxl.styles import Font, Alignment

from v012_post import lab, hdr, REC5

SHORT = "2028 年營收對齊 RPO 認列時程、股票薪酬用最新一季、毛利率對齊公司指引、同業營收預估更新；毛利率打折的結果並列"
NOTE = ("(1) FY2028 基準計費 MW 680 → 820、樂觀 800 → 910：由 10-Q 的 RPO 認列時程反推（261 億美元的 33% 在 2028-09-30 前認列，扣代墊機房收入）；"
        "(2) FY2027 股票薪酬占營收 14% → 22%：改用最新一季 3Q26 的 1.551 億美元年化；(3) 基準雲端現金毛利率 66% → 70%：使 FY2028 核心毛利率約等於 4Q26 指引中點 48%；"
        "(4) 同業前瞻 P/S 改用 12 月財報後的營收預估，AMD 股數含 OpenAI、Meta 認股權證（本公司也含 OpenAI 認股權證，同一規則）；未來 12 個月與目標時點由現價日自動算；(5) 市場共識目標價 282.55 → 210.18（12 月 5 日）；(6) Val 頁新增 0.8：同業倍數依毛利率差距打折、只看單一方法的評等。各項影響見 cbrs/README.md")


def apply(wb, PR):
    V = wb["Val"]
    r_rev, r_med = lab(V, "12 個月後的前瞻營收（情境加權）"), lab(V, "同業前瞻 P/S 中位數")
    dcf, cadj = f"B{lab(V, 'DCF 目標價（情境加權）')}", f"B{lab(V, 'Comparable 目標價（相對倍數調整後）')}"
    r = V.max_row + 3
    V.cell(r, 1, "0.8 對照（不進目標價；v0.2 起）：同業倍數依毛利率差距打折，以及只看單一方法的評等").font = Font(bold=True); r += 1
    hdr(V, r, ["項目", "數值", "", "", "說明"]); r += 1

    def row(label, f, fmt, note=""):
        nonlocal r
        V.cell(r, 1, label); V.cell(r, 2, f).number_format = fmt
        if note:
            V.cell(r, 5, note).alignment = Alignment(wrap_text=True, vertical="top")
        r += 1
        return r - 1
    g0 = row("Cerebras FY2028 核心毛利率（情境 B）", f"=PL!F{PR['B']['gm']}", "0.0%", "PL 頁；同業比較用的就是這一年的營收")
    g1 = row("晶片同業 2027 年毛利率中位數", "=peer_gm", "0.0%", "In 頁 peer_gm")
    k = row("毛利率差距打折係數（＝兩者相除，上限 1）", f"=MIN(1,B{g0}/B{g1})", "0.00", "同樣一元營收，毛利較少的公司不該拿一樣的營收倍數；營業利益率差距更大，未再往下打")
    c = row("同業倍數依毛利率差距打折：同業比較目標價", f"={cadj}*B{k}", "#,##0.00", f"同業中位數 × 係數 × 前瞻營收（B{r_med}、B{r_rev}）")
    t = row("同業倍數依毛利率差距打折：加權目標價", f"=tp_w_dcf*{dcf}+(1-tp_w_dcf)*B{c}", "#,##0.00", "DCF 不變")
    u = row("同業倍數依毛利率差距打折：上檔空間", f"=B{t}/px-1", "+0.0%;-0.0%")
    rk = row("同業倍數依毛利率差距打折：評等", "=" + REC5(f"B{u}"), "@", "主口徑（不打折）的評等見 0.3；兩者不同時，評等取決於要不要打折，不宜單獨作為方向依據")
    # 客戶認股權證的兩種一致算法與一種不一致算法；同業表 AMD 那一格的分子把 psh_amd 換成低／高
    pr = [q for q in range(1, V.max_row + 1) if V.cell(q, 2).value in ("NVDA", "AMD", "AVGO", "MRVL")]
    amd = next(q for q in pr if V.cell(q, 2).value == "AMD")
    med = lambda sh: "MEDIAN(" + ",".join(f"C{q}/psh_amd*{sh}" if q == amd else f"C{q}" for q in pr) + ")"
    for nm, sh, own, note in (("認股權證讀法甲：本公司與同業都不計尚未歸屬的客戶認股權證", "psh_amd_lo", "(sh_v-w_oai)", "AMD 用 3Q26 稀釋股數、本公司扣掉 OpenAI 尚未歸屬的 2,341 萬股；兩邊同一規則"),
                              ("認股權證讀法乙：AMD 的 3.2 億股全數計入", "psh_amd_hi", "sh_v", "兩邊都全額；採用值只計 AMD 模型估到期前會歸屬的部分"),
                              ("認股權證讀法丙：本公司計入、AMD 不計（不一致，前一輪的算法）", "psh_amd_lo", "sh_v", "只作紀錄")):
        a = row(f"{nm}：加權目標價", f"=tp_w_dcf*{dcf}*sh_v/{own}+(1-tp_w_dcf)*{med(sh)}*B{r_rev}/({own}*sh_tgt/sh_v)", "#,##0.00", note)
        b = row(f"{nm}：上檔空間", f"=B{a}/px-1", "+0.0%;-0.0%"); row(f"{nm}：評等", "=" + REC5(f"B{b}"), "@")
    a = row("只看現金流折現：上檔空間", f"={dcf}/px-1", "+0.0%;-0.0%"); row("只看現金流折現：評等", "=" + REC5(f"B{a}"), "@")
    a = row("只看同業比較：上檔空間", f"={cadj}/px-1", "+0.0%;-0.0%"); row("只看同業比較：評等", "=" + REC5(f"B{a}"), "@", "上市未滿一年，沒有歷史倍數調整，調整前後相同")
    row("放空與中立的分界：同業倍數乘上多少時，加權目標價剛好低於現價 25%", f"=(0.75*px-tp_w_dcf*{dcf})/((1-tp_w_dcf)*{cadj})", "0.00", "低於本值是放空、高於是中立；本值大於 1 表示不打折也已經是放空")
    # README 頁末展示列：橫幅與「評等的前提」補上打折結果
    R = wb["README"]; r13 = lab(R, "v1.3 展示層")
    h, q = R.cell(r13 + 1, 1), R.cell(r13 + 2, 1)
    assert str(h.value).startswith("=") and str(q.value).startswith("="), (h.value, q.value)
    rec, tpw = f"Val!B{lab(V, '投資建議')}", f"Val!B{lab(V, '目標價（DCF 與 Comparable 加權）')}"
    diff, near = f"Val!$B${rk}<>{rec}", f"ABS(0.75*px/{tpw}-1)<0.05"
    h.value = (f'=IF({diff},"在門檻上：不打折是「"&{rec}&"」，同業倍數依毛利率差距打 "&TEXT(10*Val!$B${k},"0.0")&" 折是「"&Val!$B${rk}&"」（"&TEXT(Val!$B${t},"0")&" 美元），都站得住，不宜單獨作為方向依據。",'
               f'IF({near},"在門檻上：離中立與放空的分界不到 5%，不宜單獨作為方向依據。",""))&' + h.value[1:].replace("。關鍵在 OpenAI 合約每 MW 年營收與計費 MW 的擴張速度。", "。"))
    q.value += (f'&"同業倍數依毛利率差距打折（係數 "&TEXT(Val!$B${k},"0.00")&"）時加權目標價 "&TEXT(Val!$B${t},"0.00")&" 美元、評等「"&Val!$B${rk}&"」；主口徑不打折。"')
    return f"v020_post：Val 0.8 節（第 {g0 - 2} 列起）"
