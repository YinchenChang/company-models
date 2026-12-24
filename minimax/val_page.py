# MiniMax v0.2.3（v0.2.5 換價）：估值頁 Val 與反向 DCF 頁 RevDCF（Andy 2026-11-15 決定 MiniMax 與智譜都給目標價與評等）。
# 排版與公式結構在 valcore.py（與 zhipu/builder/valcore.py 同一份程式）；本檔只提供參照與新增的 SRC／Inputs 列。
# - 現金流沿用模型既有路徑：營收 R09、EBIT＝PnL P16 營業虧損（含股份支付，不加回）、資本支出＝Inputs I22（算力預付與自建）；
#   2H26＝FY2026 − 1H26 實績（營收 S004；營業虧損＝營收 − 銷售成本 − 三項費用，S004、S020、S024–S026）。
#   算力為雲端租用（合約價口徑），已在 EBIT 扣除（折舊 − 資本支出＝0）。
# - 評價日 2026-06-30（中期報告）；其後完成的 2026-07 配售與可轉債淨額計入淨現金；股數取 2026-09-30 FF301（352.48M 股）；
#   現價 見 data/inputs/px.csv（S113；v0.2.4 為 11-13 收盤 152.4，v0.2.3 為 11-05 收盤 170.2）。可轉債轉換價 HK$335 高於現價 → 視為債務。
# - 情境 A／C：API token 量年增（I09）取高／低端，訓練算力（I17）跟著營收走，快照 data/val_scenarios.json（scripts/val_snapshots.py）。
# - 同業：基準只用智譜（2513.HK，與 MiniMax 同日收盤）；Anthropic（ANT，2026-11-19 上市；股數與淨現金讀本專案 Anthropic 模型）只並列，Inputs I62＝1 時才計入。
# - 同業法時點（v0.3 起）：同業倍數＝收盤 ÷ 現在起算 12 個月共識；本公司營收＝目標時點（現價日＋12 個月）起算 12 個月（≈ 2028 年）。valcore.py 與智譜共用不改，由 _alt() 改寫 Val 的該列。
# 兩頁不被任何既有計算頁引用；新增後既有工作表數值不變（tools/xlsx_diff.py 逐格驗證）。
import json
import os

import valcore
import px as PX  # noqa: E402  現價與同業報價（data/inputs/px.csv）

HERE = os.path.dirname(os.path.abspath(__file__))
ANT_SH, ANT_NC, ANT_F = PX.ant()
SNAP_JSON = os.path.join(HERE, 'data', 'val_scenarios.json')
SENS_JSON = os.path.join(HERE, 'data', 'val_sens.json')
ZP = '智譜 2513.HK'
ZPSRC = '智譜模型 zhipu/data/zhipu_src.yaml'

# (ID, 項目, 期間, 值, 單位, 標記, 一手/二手, 來源) — 附加在 SRC 尾端（既有列號不變）
SRC_ADD = [
    ('S142', '已發行股份（A 類 271,377,649＋B 類 81,102,534）', '2026-09-30', 352.480183, 'M 股', 'Verified', '一手',
     'MiniMax FF301 月報表 https://pdf.dfcfw.com/pdf/H2_AN202610021830089929_1.pdf（智譜模型 SRC_ZP_597 同一文件）'),
    ('S143', f'{ZP} 收盤價', PX.D, PX.ZP, 'HK$/股', 'Verified', '二手',
     'Yahoo Finance 2513.HK 日線收盤 ' + PX.D + '：' + PX.ZP_T + '；v0.2.5 為 2026-11-20 收盤 334.0；v0.2.4 為 2026-11-13 收盤 408.4；v0.2.3 為 2026-11-05 收盤 476.0（Yahoo Finance 日線；StockAnalysis HKG:2513 歷史頁同值，智譜模型 SRC_ZP_1055）'),
    ('S144', f'{ZP} 已發行股份總數（2026-09 配售後）', '2026-09-16', 487.58809, 'M 股', 'Verified', '一手', f'智譜 2026-09-13 配售公告（{ZPSRC} shares_total_post_placing2）'),
    ('S145', f'{ZP} 現金及現金等價物', '2026-06-30', 39.9372, 'RMB 億', 'Verified', '一手', f'智譜 2026 中期業績公告（{ZPSRC} SRC_ZP_211）'),
    ('S146', f'{ZP} 2026-07 H 股配售淨額', '2026-07-13', 31374.95, 'HK$M', 'Verified', '一手', f'智譜 2026-09-13 公告（{ZPSRC} SRC_ZP_536）'),
    ('S147', f'{ZP} 2026-09 H 股配售淨額', '2026-09-16', 15664.13, 'HK$M', 'Verified', '一手', f'智譜 2026-09-13 公告（{ZPSRC} SRC_ZP_544）'),
    ('S148', f'{ZP} 可換股債券淨額', '2026-09-18', 3010.77, '$M', 'Verified', '一手', f'智譜 2026-09-13 公告（{ZPSRC} SRC_ZP_547）'),
    ('S149', f'{ZP} 銀行借款', '2026-06-30', 22.2479, 'RMB 億', 'Verified', '一手', f'智譜 2026 中期業績公告（{ZPSRC} SRC_ZP_213）'),
    ('S150', f'{ZP} 可換股債券本金（換股價 HK$892.5，價外）', '2026-09-18', 201.4, 'RMB 億', 'Verified', '一手', f'智譜 2026-09-13 公告（{ZPSRC} SRC_ZP_545）'),
    ('S151', f'{ZP} 租賃負債（1H26 未揭露，沿用最近一期）', '2025-12-31', 5.4514, 'RMB 億', 'Verified', '一手', f'智譜 2025 年度業績公告（{ZPSRC} lease_liab_fy25）'),
    ('S152', f'{ZP} 共識營收（stockanalysis，28 位）', 'FY2026E', 62.9, 'RMB 億', 'Interested-party', '二手', 'stockanalysis.com/quote/hkg/2513/forecast（2026-11-19 更新）；v0.2.7 用 60.48（simplywall.st 2026-10-06，與智譜模型同）'),
    ('S153', f'{ZP} 共識營收（stockanalysis）', 'FY2027E', 197.3, 'RMB 億', 'Interested-party', '二手', '同 S152；v0.2.7 用 180.13'),
    ('S154', f'{ZP} 模型匯率 HKD/CNY 中間價', '2026-09-28', 0.85923, 'RMB/HK$', 'Verified', '二手（含一手轉載）', f'CFETS 中間價（{ZPSRC} 的 Inputs fx_hkdcny）；同業倍數以智譜模型同一匯率換算'),
    ('S155', f'{ZP} 模型匯率 USD/CNY 中間價', '2026-09-28', 6.7399, 'RMB/$', 'Verified', '二手（含一手轉載）', f'CFETS 中間價（{ZPSRC} 的 Inputs fx_usdcny）'),
    # v0.2.7（2026-12-07，Gemini G-A01 第 10 批 A01-minimax-01；規格 3a）：租賃負債、受限現金、FVOCI 上市權益投資
    ('S156', '租賃負債（流動 2,035＋非流動 1,833 千美元）', '2026-06-30', 3.868, '$M', 'Verified', '一手', 'MiniMax 2026 Interim Report（港交所 2026093002173，2026-09-30）簡明綜合財務狀況表 p.35–36'),
    ('S157', '受限現金（流動 752＋非流動 41 千美元；含在 S041 公司口徑現金結餘內）', '2026-06-30', 0.793, '$M', 'Verified', '一手', 'MiniMax 2026 Interim Report（港交所 2026093002173，2026-09-30）簡明綜合財務狀況表 p.35–36；p.10 現金結餘 1,322.8 含受限現金 0.8'),
    ('S158', '以公允價值計量且其變動計入其他全面收益的金融資產（上市權益投資，非流動）', '2026-06-30', 7.653, '$M', 'Verified', '一手', 'MiniMax 2026 Interim Report（港交所 2026093002173，2026-09-30）簡明綜合財務狀況表 p.35–36；附註 14：上市權益投資以市場報價計量'),
    # v0.3（2026-12-25）：公司年化營收目標、12 月券商預估、第二家同業 Anthropic
    ('S159', '券商會議紀要轉述：管理層對 2026 年底年化營收 10 億美元「充滿信心」（公司沒有公告）', '2026-12 底', 1000, '$M', 'Interested-party', '二手', '高盛 2026-07-03 電話會議紀要的媒體轉述：管理層「對 2026 年底實現 10 億美元 ARR 目標充滿信心」（news.qq.com/rain/a/20260704A07JO700）'),
    ('S160', '高盛預估：2026 年底年化營收（M4 上線後）', '2026-12 底', 1200, '$M', 'Interested-party', '二手', '2026-12 高盛報告轉述：2026 年底 12 億、2027 年底 34 億美元，前者高於券商轉述的公司目標（binance.com/zh-CN/square/post/396231700157959）'),
    ('S161', '高盛預估：2027 年底年化營收', '2027-12 底', 3400, '$M', 'Interested-party', '二手', '同 S160'),
    ('S162', '高盛：M4 海外綜合實收單價', '2026-12', 0.12, '$/M', 'Interested-party', '二手', '同 S160；中國境內約人民幣 0.73 元／百萬 token'),
    ('S163', '12 月三家券商 2026 年營收預估平均（中金 404、摩根士丹利 500、高盛 517）', 'FY2026E', 473.67, '$M', 'Derived', '二手', '中金 2026-12-14（stock.10jqka.com.cn/hks/20261214/c682832763.shtml）；摩根士丹利 2026-12-04（longbridge.com/en/news/307886396）；高盛 2026-12（雪球轉述）；都有承銷與客戶關係誘因'),
    ('S164', '12 月兩家券商 2027 年營收預估平均（中金 1,503、摩根士丹利 1,497）', 'FY2027E', 1500, '$M', 'Derived', '二手', '同 S163；中金把 2027 年預估上調 147%'),
    ('S165', '摩根士丹利 2028 年營收預估', 'FY2028E', 3727, '$M', 'Interested-party', '二手', 'longbridge.com/en/news/307886396（2026-12-04）；同份報告 2028 年 EBITDA −1,178'),
    ('S166', 'API 牌價：M4 輸入（海外）', '2026-12-03 起', 0.80, '$/M', 'Interested-party', '二手', '中金 2026-12-14 轉述；摩根士丹利稱比 M3 高約 60%（中國境內輸入 5、輸出 20 元人民幣）；M3 為 0.30（S056）'),
    ('S167', 'API 牌價：M4 輸出（海外）', '2026-12-03 起', 3.10, '$/M', 'Interested-party', '二手', '同 S166；快取讀取 0.05，低於 M3 的 0.06'),
    ('S168', '12 月五家券商目標價平均（中金 786、高盛 760、傑富瑞 533、摩根士丹利 300、花旗 240）', '2026-12-14', 523.8, 'HK$/股', 'Derived', '二手', '12 月 3 日至 14 日媒體轉述；高低差三倍以上；摩根大通在 M3 後降為中立，未取得目標價'),
    ('S169', 'Anthropic（ANT）收盤價', PX.D_ANT, PX.ANT, '$/股', 'Verified', '二手', 'Yahoo Finance 日線收盤（markets/prices/closes_latest.csv）'),
    ('S170', 'Anthropic 評價股數', '2026-09-30 pro forma', ANT_SH, '十億股', 'Derived', '一手', '本專案 Anthropic 模型 Val 頁評價股數合計（' + ANT_F + '；最終招股說明書）'),
    ('S171', 'Anthropic 淨現金', '2026-09-30 pro forma', ANT_NC, '$B', 'Derived', '一手', '本專案 Anthropic 模型 Val 頁淨現金（' + ANT_F + '）'),
    ('S172', 'Anthropic 共識營收（49 位）', 'FY2026E', 53.78, '$B', 'Interested-party', '二手', 'seekingalpha.com/symbol/ANT/earnings/estimates（頁面價格 2026-12-21）'),
    ('S173', 'Anthropic 共識營收（50 位）', 'FY2027E', 133.59, '$B', 'Interested-party', '二手', '同 S172'),
]

# 純量：(ID, 項目, 單位, 值, 低, 高, 標記, 說明) — 附加在 INPUTS 尾端
INP_ADD = [
    ('I35', '估值：無風險利率 rf（美國 10 年期公債 CMT）', '比例', 0.0486, 0.0386, 0.0586, 'Analogy',
     '2026-11-06 4.86%（ycharts 轉 Treasury CMT；與 Anthropic v0.2.0 SRC_ANT_576 同一來源）；港股港元計價、聯繫匯率，沿用美元 rf（判斷類，待確認）'),
    ('I36', '估值：β（Blume 調整後）', '倍', 1.248, 1.0, 1.6, 'Analogy',
     'Anthropic v0.2.0 同業（PLTR、CRWD、NET、SNOW、DDOG）5 年 β 中位數 1.37 → Blume 1.248；MiniMax 2026-01 上市，自身 β 期間不足（判斷類）'),
    ('I37', '估值：股權風險溢酬 ERP', '比例', 0.05, 0.04, 0.06, 'Assumed', '個股DCF標準規格第 2 節預設 5%（4–6%）；未另加中國國家風險溢酬（判斷類，Sens 6% 涵蓋）'),
    ('I38', '估值：稅前債務成本利差（kd＝rf＋利差）', '比例', 0.02, 0.01, 0.04, 'Assumed', '樣板 Anthropic val_kd_spread；債務為銀行借款與零息可轉債，利差無揭露'),
    ('I39', '估值：稅率', '比例', 0.25, 0.15, 0.25, 'Assumed', '中國企業所得稅 25%（高新技術企業 15% 為低值）；扣評價日起自身累積虧損'),
    ('I40', '估值：WACC 調整（敏感度用）', '比例', 0.0, -0.01, 0.01, 'Decision', '基準 0；Sens ±1pt'),
    ('I41', '估值：永續成長率 g', '比例', 0.03, 0.02, 0.04, 'Assumed', '個股DCF標準規格第 3 節 g 3%（2–4%）'),
    ('I42', '估值：RONIC − WACC（0＝價值中性）', '比例', 0.0, 0.0, 0.05, 'Assumed', '個股DCF標準規格第 3 節 RONIC＝WACC'),
    ('I43', '估值：期中慣例與 2H26 半年（定義常數）', '年', 0.5, 0.5, 0.5, 'Decision', '定義'),
    ('I44', '估值：目標時點（評價日後年數）', '年', PX.T_TGT, PX.T_TGT, PX.T_TGT, 'Derived', '（現價日 ' + PX.D + ' − 評價日 2026-06-30）÷ 365 ＋ 12 個月；每週換價時由 px.py 自動算（v0.2.7 以前停在 1.35）'),
    ('I45', '估值：延伸期 2033 年營收年增率（由 FY2030 年增線性收斂）', '比例', 0.10, 0.05, 0.15, 'Assumed', '樣板 Anthropic ext_g33 10%（5–15%）'),
    ('I46', '估值：延伸期營業利益率加碼（2033 年相對 FY2030，線性）', '比例', 0.0, 0.0, 1.1, 'Assumed',
     '樣板 Anthropic ext_m_add 基準 0（維持 FY2030 利益率）；高值 1.1＝2033 年利益率約 +13%（成熟軟體水準），只作敏感度'),
    ('I47', '估值：累積虧損扣抵無限開關（1＝不課稅）', '開關', 0, 0, 1, 'Decision', '樣板 Anthropic val_nol_inf_switch'),
    ('I48', '估值：營運資金率（占營收增量）', '比例', 0.0, -0.05, 0.05, 'Assumed', '樣板 Anthropic val_wc_rate 0（±5%）；1H26 合約負債增加（預收）方向為正向'),
    ('I49', f'估值：NTM 營收中 FY2026 的權重（{PX.D} 起：2026 剩餘 {PX.W26_DAYS} 天 ÷ 365）', '比例', PX.W26, PX.W26, PX.W26, 'Derived', 'SpaceX v0.2.7 NTM 加權法；同業倍數用；本模型目標時點起算的一年，FY2027 的權重也是這個數；每週換價時由 px.py 依現價日自動算（v0.2.7 以前停在 0.153）'),
    ('I50', '估值：Comparable 相對倍數調整開關（0＝不調整）', '開關', 0, 0, 1, 'Decision',
     '基準不調整：同業同為虧損中的 AI 模型公司（判斷類）；1＝倍數 × MIN(上限, 1＋FY2030 EBIT 利益率)，只作敏感度'),
    ('I51', '估值：Comparable 調整係數上限', '倍', 1.0, 1.0, 1.0, 'Decision', '樣板 Anthropic val_comp_cap'),
    ('I52', '估值：DCF 權重（其餘為 Comparable）', '比例', 0.5, 0.25, 0.75, 'Decision', '個股模型原則：DCF 與 Comparable 各半（判斷類）'),
    ('I53', '估值：情境 A 權重', '比例', 0.25, 0.25, 0.25, 'Decision', '個股DCF標準規格第 3 節 25／50／25'),
    ('I54', '估值：情境 B 權重', '比例', 0.5, 0.5, 0.5, 'Decision', '同上'),
    ('I55', '估值：情境 C 權重', '比例', 0.25, 0.25, 0.25, 'Decision', '同上'),
    ('I56', '評等邊界：強力買進（上檔空間 >）', '比例', 0.5, 0.5, 0.5, 'Decision', '原則第 24 條'),
    ('I57', '評等邊界：買進（上檔空間 >）', '比例', 0.25, 0.25, 0.25, 'Decision', '原則第 24 條'),
    ('I58', '評等邊界：中立（上檔空間 ≥）', '比例', -0.25, -0.25, -0.25, 'Decision', '原則第 24 條'),
    ('I59', '評等邊界：放空（上檔空間 ≥）', '比例', -0.5, -0.5, -0.5, 'Decision', '原則第 24 條'),
    ('I60', '評等：距邊界揭露門檻', '比例', 0.05, 0.05, 0.05, 'Decision', '原則第 36 條'),
    ('I61', '百分點換算（定義常數）', '倍', 100, 100, 100, 'Decision', '定義'),
    ('I62', '估值：同業納入 Anthropic（1＝納入；0＝只用智譜）', '開關', 0, 0, 1, 'Decision', '基準只用智譜：Anthropic 未來 12 個月營收約是 MiniMax 的近百倍、2026 年自由現金流已為正，規模與獲利都不可比，只並列。代價：同業剩一家，而智譜模型的同業又只有 MiniMax，兩檔循環引用，把握低'),
    ('I63', '估值：目標時點起算 12 個月營收中 FY2029 的權重', '比例', PX.W29, PX.W29, PX.W29, 'Derived', '現價日＋12 個月起算的一年；FY2027 的權重＝I49，其餘為 FY2028；每週換價時由 px.py 依現價日自動算'),
]
KEYMAP = {'val_rf': 'I35', 'val_beta': 'I36', 'val_erp': 'I37', 'val_kd_spread': 'I38', 'val_tax': 'I39', 'val_wacc_adj': 'I40', 'val_g': 'I41',
          'val_ronic_add': 'I42', 'half': 'I43', 'val_t_tgt': 'I44', 'val_ext_g33': 'I45', 'val_ext_m_add': 'I46', 'val_nol_inf': 'I47',
          'val_wc_rate': 'I48', 'val_ntm_w26': 'I49', 'val_comp_adj_sw': 'I50', 'val_comp_cap': 'I51', 'val_w_dcf': 'I52', 'val_w_a': 'I53',
          'val_w_b': 'I54', 'val_w_c': 'I55', 'val_r_sb': 'I56', 'val_r_b': 'I57', 'val_r_n': 'I58', 'val_r_s': 'I59', 'val_r_near': 'I60', 'val_pct': 'I61'}


def _load(p):
    return json.load(open(p, encoding='utf-8')) if os.path.exists(p) else {}


def build(wb, REG, YCOL):
    S = lambda sid: f"SRC_MM!$E${REG[sid]['row']}"                       # noqa: E731
    I = lambda k: f"Inputs!$D${REG[KEYMAP.get(k, k)]['row']}"            # noqa: E731
    Y = lambda rid, y: f"{REG[rid]['sheet']}!${YCOL[y]}${REG[rid]['row']}"  # noqa: E731
    fx = I('I01')
    snap = _load(SNAP_JSON)
    sens = _load(SENS_JSON)
    op1h = f"({S('S004')}-{S('S020')}-{S('S024')}-{S('S025')}-{S('S026')})"
    src_B = {
        'rev': [f"={Y('R09', 2026)}-{S('S004')}"] + [f"={Y('R09', y)}" for y in range(2027, 2031)],
        'ebit': [f"={Y('P16', 2026)}-{op1h}"] + [f"={Y('P16', y)}" for y in range(2027, 2031)],
        'cx': [f"=MAX(0,-{Y('F07', 2026)}-({S('S050')}-{S('S049')}))"] + [f"=-{Y('F07', y)}" for y in range(2027, 2031)],
        'ma': ["=0"] * 5,
        'fy': [f"={Y('R09', y)}" for y in (2025, 2026, 2027)],
    }
    zfx, zufx = S('S154'), S('S155')
    cfg = dict(
        I=I, unit='$M', ps_unit='$／股', cur='美元',
        title='Val — 估值頁（v0.3.0）：DCF（FCFF）50%＋同業 EV／NTM 營收 50%；情境 A／B／C 25／50／25；評價日 2026-06-30、現價 ' + PX.D + ' 收盤',
        sub=('FCFF＝EBIT（PnL P16 營業虧損，含股份支付不加回）− 稅（25% × 正 EBIT，扣評價日起自身虧損）− 資本支出（Inputs I22 算力預付與自建）− 營運資金增加。'
             '終值＝NOPAT(2033) ×(1 − g ÷ RONIC) ÷ (WACC − g)。情境 A、C 為快照值（藍字；scripts/val_snapshots.py），B 為活公式。判斷類參數（WACC 組成、同業、權重）依樣板慣例預設，待確認。'),
        sub2='本頁不被任何既有計算頁引用。單位：百萬美元、百萬股、美元／股；目標價以港元表示（× 港幣兌美元 I01）。',
        val_date='2026-06-30（pro forma：計入其後完成的配售與可轉債）', px_date=PX.D,
        px=S('S113'), px_note='S113（Yahoo Finance 0100.HK 日線；StockAnalysis 同值）',
        pxfx=f"1/{fx}", pxfx_note='÷ 港幣兌美元 7.78（Inputs I01）',
        shares=S('S142'), shares_unit='M 股', shares_label='評價股數＝2026-09-30 已發行股份（FF301；百萬股）',
        shares_note='S142；FF301（2026-10-31 月報表，2026-11-05 呈交）：庫存股 0、未行使購股權 0、激勵計劃未授出額度 15,310,465 股不計；可轉債可換 19,402,985 股、換股價 HK$335 價外，不計換股股數。既有 Valuation 頁 V02 仍用 S051（349.2M），不改',
        cash_items=[
            ('2026-06-30 現金結餘（公司口徑：現金＋定存＋理財）', S('S041'), 'S041'),
            ('＋2026-07 配售新股淨額', Y('F03', 2026), 'Funding F03'),
            ('＋2026-07 可轉債淨額', Y('F04', 2026), 'Funding F04'),
            ('− 計息銀行借款（2026-06-30）', f"-{S('S048')}", 'S048'),
            ('− 可轉債本金（價外，視為債務）', f"-{S('S044')}/{fx}", 'S044 ÷ I01'),
            ('− 租賃負債（流動＋非流動，2026-06-30）', f"-{S('S156')}", 'S156（規格 3a 全額；v0.2.7 起）'),
            ('− 受限現金（含在公司口徑現金結餘內）', f"-{S('S157')}", 'S157（規格 3a 排除；v0.2.7 起）'),
            ('＋上市權益投資（FVOCI，非流動）', S('S158'), 'S158（規格 3a 非營業權益投資；v0.2.7 起）'),
        ],
        debt=f"{S('S048')}+{S('S044')}/{fx}+{S('S156')}", debt_note='銀行借款＋可轉債本金＋租賃負債（S156，v0.2.7 起登錄；原為資料缺口）',
        rf_note='Inputs I35：美國 10 年期公債 4.86%（2026-11-06；同 Anthropic v0.2.0）',
        beta_note='Inputs I36：Anthropic v0.2.0 同業 β 中位數 Blume 調整 1.248（Analogy；判斷類）',
        ttgt_note='Inputs I44：評價日至現價日的年數＋12 個月，隨每週換價自動算',
        src_zh={'rev': '總營收（Revenue R09；2H26＝FY2026 − 1H26 實績）', 'ebit': 'EBIT＝營業虧損（PnL P16；2H26＝FY2026 − 1H26 實績）',
                'cx': '資本支出（Inputs I22 算力預付與自建；2H26 扣 1H26 已發生）', 'ma': '併購現金支出（無）'},
        scn_desc={'A': 'API token 量年增取高端（5.9／1.28／0.77／0.52），訓練算力跟著放大', 'B': '基準（活公式）', 'C': 'API token 量年增取低端（1.8／0.34／0.17／0.18），訓練算力縮減'},
        sens=sens,
        snap=snap.get('scenarios', {}), snap_note=f"{snap.get('model', '')}；scripts/val_snapshots.py",
        snap_check=(snap.get('scenarios', {}).get('B', {}) or {}).get('check'),
        src_B=src_B,
        ebit_note='PnL P16（含股份支付）；1H26 營業虧損＝營收 − 銷售成本 − 銷售及分銷 − 行政 − 研發（S004、S020、S024–S026）；理財收益不計（FCFF）',
        cx_note='Inputs I22：2026 年 322（1H26 物業廠房設備與預付款已增 322.3，2H26 取差額下限 0）；2027 起 0',
        ma_note='無已承諾併購',
        peer_date_note='市值一律 ' + PX.D + ' 收盤；淨現金為 2026-06-30 pro forma；共識營收為最近一次彙整',
        peers=[dict(name='智譜（2513.HK）', unit='RMB 億', px=S('S143'), pxfx=zfx, shares=f"{S('S144')}/100",
                    netcash=(f"{S('S145')}+{S('S146')}*{zfx}/100+{S('S147')}*{zfx}/100+{S('S148')}*{zufx}/100-{S('S149')}-{S('S150')}-{S('S151')}"),
                    c26=S('S152'), c27=S('S153'),
                    note='收盤價 ' + PX.D + ' HK$' + PX.ZP_T + '（v0.2.4 為 11-13 收盤 408.4；v0.2.3 為 11-05 收盤 476.0）；股數 2026-09 配售後；淨現金＝6-30 現金＋07／09 配售與可換股債券淨額 − 銀行借款 − 可換股債券本金 − 租賃負債（智譜模型同一匯率）；'
                         '共識 FY2026 62.9、FY2027 197.3 億元（stockanalysis，2026-11-19）；智譜模型目前仍用 10 月 6 日的 60.48、180.13；智譜的同業又只有 MiniMax，兩檔互相參照'),
               dict(name='Anthropic（ANT）', unit='$B', px=S('S169'), pxfx='1/1', shares=S('S170'), netcash=S('S171'), c26=S('S172'), c27=S('S173'),
                    note='現價為美元 ' + PX.D_ANT + ' 收盤；股數與淨現金讀本專案 Anthropic 模型；共識為 Seeking Alpha 彙整。I62＝0 時不計，倍數列在第 8 節對照。規模約為 MiniMax 的百倍、2026 年自由現金流為正')],
        mult_note='只剩智譜一家（I62＝0），不是真正的中位數；智譜的同業又只有 MiniMax，互相參照。納入 Anthropic 的結果見第 8 節',
        self=dict(c26=S('S163'), c27=S('S164'), note='12 月券商預估平均：2026 年 474（S163）、2027 年 1,500（S164）；9 月底的彙整共識為 452、1,030 與 1,360，早於 M4'),
        gate=f"SUM(Funding!$E${REG['F06']['row']}:$I${REG['F06']['row']})+SUM(Funding!$E${REG['F07']['row']}:$I${REG['F07']['row']})",
        gate_note='Funding F06 營運燒錢（經調整淨利）＋F07 算力預付與自建，FY2026–FY2030 合計',
        cons_tp=S('S168'), cons_label='五家券商平均，2026-12-14',
        cons_note='S168：中金 786、高盛 760、傑富瑞 533、摩根士丹利 300、花旗 240；有利害關係，只作對照。9 月底 23 位平均為 588.79（S084）',
        method=('DCF（FCFF；EBIT＝PnL P16、股份支付不加回；稅 25% 扣自身虧損；WACC＝CAPM〔rf 4.86%、β 1.248、ERP 5%〕與債務加權；終值 RONIC＝WACC、g 3%；'
                '延伸期 2031–2033 營收年增收斂到 10%、利益率維持 FY2030）50%＋同業 EV／NTM 營收（基準只用智譜；倍數用現在起算 12 個月共識，乘上目標時點起算 12 個月〔≈2028 年〕的本模型營收；不做相對倍數調整）50%；情境 A／B／C 25／50／25'),
    )
    P = valcore.build_val(wb, cfg)
    R = valcore.build_revdcf(wb, cfg, P)
    _alt(wb, P, I, S)
    return P, R


def _alt(wb, P, I, _S):
    """Val 第 8 節（v0.3）：對照，不進目標價。只看單一方法、同業與時點換口徑、同業倍數依獲利打折、淨現金扣燒錢各是什麼評等；全部是活公式，跟著每週換價走。
    另把同業表的表頭與 Anthropic 列處理好（valcore.py 與智譜模型共用，不在那邊改）。"""
    ws = wb['Val']
    lab = {ws.cell(r, 1).value: r for r in range(1, ws.max_row + 1) if isinstance(ws.cell(r, 1).value, str)}
    hr = lab['同業']; rz = lab['智譜（2513.HK）']; ra = lab['Anthropic（ANT）']
    ws[f'C{hr}'] = '現價（交易幣別）'
    sw = I('I62')
    ant = ws[f'J{ra}'].value[1:]
    ws[f'J{ra}'] = f'=IF({sw}=1,' + ant + ',"不計")'
    ws[f'D{ra}'] = '=1/1'
    X = dict(A='C', B='D', C='E')
    # 同業法時點：本公司營收改為目標時點（現價日＋12 個月）起算的 12 個月（valcore 與智譜共用，不在那邊改）
    w27, w29, rn = I('I49'), I('I63'), P['ntm']
    old = {s: ws[f'{X[s]}{rn}'].value[1:] for s in 'ABC'}                    # 現在起算 12 個月（前一輪的口徑，只並列）
    for s in 'ABC':
        v = lambda col: f"${col}${P[s + '_rev']}"                            # noqa: E731,B023
        ws[f'{X[s]}{rn}'] = f"={w27}*{v('D')}+(1-{w27}-{w29})*{v('E')}+{w29}*{v('F')}"
    ws[f'A{rn}'] = '本模型 NTM 營收（各情境）＝目標時點起算 12 個月：FY2027 × I49 ＋ FY2028 ＋ FY2029 × I63'
    ws[f'K{rn}'] = '目標時點＝現價日＋12 個月；同業倍數仍是現價 ÷ 現在起算 12 個月共識。前一輪用現在起算 12 個月（≈FY2027），結果見第 8 節'
    ws[f'K{rn}'].font = valcore.F_NOTE
    RV = wb['RevDCF']
    for row in RV.iter_rows(min_col=1, max_col=1):
        if isinstance(row[0].value, str) and 'NTM 營收' in row[0].value and row[0].value.startswith(('現價隱含的 EV', '支持現價', '模型：NTM')):
            valcore.put(RV, f'C{row[0].row}', '本模型 NTM 營收＝目標時點（現價日＋12 個月）起算的 12 個月，≈FY2028', valcore.F_NOTE)
    c = lambda k: f"$C${P[k]}"                                             # noqa: E731
    U = lambda t: f"({t}/{c('px')}-1)"                                     # noqa: E731
    rate = lambda u: (f'IF({u}>{I("val_r_sb")},"強力買進",IF({u}>{I("val_r_b")},"買進",IF({u}>={I("val_r_n")},"中立",IF({u}>={I("val_r_s")},"放空","強力放空"))))')  # noqa: E731
    # 走到目標時點前預估會花掉的現金：2H26＋FY2027 ×（1 − I49）＋FY2028 × I63 的自由現金流
    left = lambda s: f"MAX(0,{c('netcash')}+$C${P['d' + s + '_fcff']}+(1-{w27})*$D${P['d' + s + '_fcff']}+{w29}*$E${P['d' + s + '_fcff']})"  # noqa: E731

    def comp(mult, adj=False, ntm=None, scale='1', burn=False):
        """三情境加權的同業比較每股（港元）；adj＝倍數依 2030 年營業利益率打折；ntm＝換營收口徑；burn＝淨現金扣掉到目標時點的燒錢。"""
        t = []
        for s, w in zip('ABC', ('val_w_a', 'val_w_b', 'val_w_c')):
            k = f"MIN({I('val_comp_cap')},MAX(0,1+$G${P['d' + s + '_m']}))" if adj else '1'
            n = f"({ntm[s]})" if ntm else f"${X[s]}${rn}"
            nc = left(s) if burn else c('netcash')
            t.append(f"{I(w)}*MAX({nc}/{c('shares')},({mult}*{k}*{n}*{scale}+{nc})/{c('shares')})/{c('pxfx')}")
        return '(' + '+'.join(t) + ')'
    dcf_burn = '(' + '+'.join(f"{I(w)}*{left(s)}/{c('shares')}/{c('pxfx')}" for s, w in zip('ABC', ('val_w_a', 'val_w_b', 'val_w_c'))) + ')'
    r = ws.max_row + 2
    valcore.put(ws, f'A{r}', '8. 對照（不進目標價；v0.3 起）：兩種估值方法一不一致、換掉同業、時點或處理方式後是什麼評等', valcore.F_BOLD, fill=valcore.FILL_SEC)
    r += 1
    valcore.header(ws, r, ['讀法', '單位', '目標價', '上檔空間', '評等', '', '', '', '', '', '說明'])
    w = I('val_w_dcf')
    half = lambda cm, d=None: f"({w}*{d or c('tpdcf')}+(1-{w})*{cm})"       # noqa: E731
    both = f"(({ant})+$J${rz})/2"
    ms = f"{_S('S165')}/$D${rn}"
    rows = [
        ('讀法：只看現金流折現', c('tpdcf'), '三個情境的企業價值都是負的，這個數字其實是 2026-06-30 的每股淨現金以股權成本推到目標時點，沒有扣掉之後會燒掉的錢'),
        ('讀法：只看同業比較（等於把失效的現金流折現剔除）', c('tpcm'), '同業倍數未依歷史或獲利調整'),
        ('讀法：同業倍數依 2030 年虧損程度打折，兩法各半', half(comp(c('mult'), True)), '倍數 × MAX(0, 1＋2030 年營業利益率)；等同 Inputs I50＝1'),
        ('讀法：營收用現在起算 12 個月，兩法各半', half(comp(c('mult'), ntm=old)), '前一輪的時點口徑（≈FY2027 營收）；目標價是 12 個月後的，應該用再往後一年的營收。反面理由：成長率會由 2.8 倍降到 1.5 倍，倍數本來就會收縮'),
        ('讀法：淨現金扣掉到目標時點的燒錢，兩法各半', half(comp(c('mult'), burn=True), dcf_burn), '下限與同業比較都改用目標時點剩下的淨現金，且不再以股權成本往上滾'),
        ('讀法：淨現金扣燒錢且倍數依虧損打折，兩法各半', half(comp(c('mult'), True, burn=True), dcf_burn), '兩項一起改'),
        ('讀法：同業納入 Anthropic 取中位數，兩法各半', half(comp(both)), '等同 I62＝1；規模差近百倍，只並列'),
        ('讀法：營收改用摩根士丹利 2028 年預估，兩法各半', half(comp(c('mult'), scale=f"({ms})")), '三個情境同比例放大到基準＝S165；單一券商、有承銷與客戶關係'),
    ]
    for nm_, f, note in rows:
        r += 1
        valcore.put(ws, f'A{r}', nm_, valcore.F_CALC); valcore.put(ws, f'B{r}', 'HKD／股', valcore.F_CALC)
        valcore.put(ws, f'C{r}', '=' + f, fmt='#,##0.00'); valcore.put(ws, f'D{r}', f"=C{r}/{c('px')}-1", fmt='0.0%')
        valcore.put(ws, f'E{r}', f'=IF(AND(C{P["gate"]}<0,D{r}>{I("val_r_b")}),"收支不足",' + rate(f'$D{r}') + ')', fmt='@'); valcore.put(ws, f'K{r}', note, valcore.F_NOTE)
    r += 1
    valcore.put(ws, f'A{r}', '讀法：同業倍數低於多少會變成放空（基準兩法各半）', valcore.F_CALC); valcore.put(ws, f'B{r}', '倍', valcore.F_CALC)
    den = '+'.join(f"{I(k)}*${X[s]}${rn}" for s, k in zip('ABC', ('val_w_a', 'val_w_b', 'val_w_c')))
    valcore.put(ws, f'C{r}', f"=((((1+{I('val_r_n')})*{c('px')}-{w}*{c('tpdcf')})/(1-{w}))*{c('pxfx')}*{c('shares')}-{c('netcash')})/({den})", fmt='0.00')
    valcore.put(ws, f'K{r}', '三情境都未觸及每股淨現金下限時成立', valcore.F_NOTE)
    for lab_, f, unit, note in (('對照：Anthropic 的營收倍數（只並列）', ant, '倍', '市場 EV ÷ 現在起算 12 個月共識營收'),
                                ('對照：Anthropic 未來 12 個月共識營收 ÷ 本公司', f"({w27}*$G${ra}+(1-{w27})*$H${ra})*1000/{c('selfntm')}", '倍', '規模差距；不納入基準的主因'),
                                ('對照：到目標時點剩下的淨現金（基準情境，每股）', f"{left('B')}/{c('shares')}/{c('pxfx')}", 'HKD／股', '2026-06-30 淨現金加 2H26 到目標時點的自由現金流')):
        r += 1
        valcore.put(ws, f'A{r}', lab_, valcore.F_CALC); valcore.put(ws, f'B{r}', unit, valcore.F_CALC); valcore.put(ws, f'C{r}', '=' + f, fmt='0.00'); valcore.put(ws, f'K{r}', note, valcore.F_NOTE)
