"""每週換價的 PR 試跑範圍（2026-12-19）：PR 改到哪些東西時，合併前要先跑一次換價流程。

為什麼：12-05、12-13、12-19 三次排程失敗，都是模型改版或新接入合併時沒有走過換價流程（嚴格模式錨點、敏感度快照、
runner 的 Python 版本、別家模型的名稱檢查），到週六排程才爆。所以改由 PR 階段在同一個 workflow、同一個環境先跑一次。

讀標準輸入的變動檔清單（一行一個路徑），輸出給 GITHUB_OUTPUT 的兩行：
  run=true|false       要不要試跑（快照分片＋cascade＋核對；不推 main、不發布）
  buyers=<資料夾…>     要重建的算力買賣方（run_buyers.sh 的代號；空白＝不跑該工作）
規則：
  - 共用工具或流程本身（SHARED）變動 → 全部試跑、全部買賣方。
  - 有換價清單（px_inputs.json）的模型資料夾、上游（markets/、siliconomics/）變動 → 試跑。
  - 買賣方資料夾變動 → 試跑並重建該家。
用法：gh api …/pulls/<n>/files … | python3 tools/weekly_px/preflight_scope.py
"""
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
BUYERS = {"alphabet": "alphabet", "amazon": "amazon", "microsoft": "microsoft", "nebius": "nebius",
          "coreweave": "coreweave", "zhipu": "zhipu", "anthropic": "anthropic", "spacex": "spacex", "physical_ai/tesla": "tesla",
          "qualcomm": "qualcomm", "amphenol": "amphenol", "celestica": "celestica", "meta": "meta", "minimax": "minimax", "oracle": "oracle"}
SHARED = ("tools/weekly_px/", ".github/workflows/weekly-px.yml", ".github/workflows/ai-semis-build.yml",
          "siliconomics/tools/", "tools/company_html/", "tools/textdb/", "tools/coord/", "tools/model_governance/",
          "tools/xlsx_diff.py", "tools/segment_check/", "markets/prices/anchor", "markets/invest_map/", "markets/overview/")
UPSTREAM = ("markets/", "siliconomics/")


def scope(paths):
    run, buyers = False, set()
    for p in paths:
        p = p.strip()
        if not p:
            continue
        if p.startswith(SHARED):
            return True, sorted(set(BUYERS.values()))
        if p.startswith(UPSTREAM):
            run = True
        top = p.split("/")[0]
        for d, b in BUYERS.items():
            if p.startswith(d + "/"):
                run = True
                buyers.add(b)
        if top not in BUYERS and os.path.exists(os.path.join(ROOT, top, "px_inputs.json")):
            run = True
    return run, sorted(buyers)


if __name__ == "__main__":
    run, buyers = scope(sys.stdin.read().splitlines())
    print(f"run={'true' if run else 'false'}")
    print(f"buyers={' '.join(buyers)}")
