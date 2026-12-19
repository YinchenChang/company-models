"""每週換價的隔離彙整（2026-12-19）：一檔失敗只隔離那一檔，隔離太多才整週停下。

讀 build/weekly_skip/*.csv（run.sh 快照、cascade、HTML，與 run_buyers.sh 寫的「資料夾,階段,紀錄檔」），
寫 markets/prices/model_skipped.csv（隨換價提交；verify.py 不核這些資料夾）與 build/weekly_skip/alert.md（workflow 開提醒用）。

被隔離的模型：資料夾還原成已提交版本，沿用上週價格與評等；地圖現價照常換，上檔空間以該模型上週的目標價計算。
隔離家數超過有換價清單模型的一成（與收盤隔離同一門檻，Andy 2026-11-30）視為系統性問題：結束碼 2，整週不推 main。

用法：python3 tools/weekly_px/skip_report.py [收盤日]
"""
import csv
import glob
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
LIMIT = 0.10


def models():
    ms = glob.glob(os.path.join(ROOT, "*", "px_inputs.json")) + glob.glob(os.path.join(ROOT, "physical_ai", "*", "px_inputs.json"))
    return sorted(os.path.relpath(os.path.dirname(m), ROOT) for m in ms)


def main():
    day = sys.argv[1] if len(sys.argv) > 1 else ""
    rows = {}
    for p in sorted(glob.glob(os.path.join(ROOT, "build", "weekly_skip", "*.csv"))):
        for line in open(p, encoding="utf-8"):
            parts = line.rstrip("\n").split(",", 2)
            if len(parts) == 3 and parts[0]:
                rows.setdefault(parts[0], []).append((parts[1], parts[2]))
    out = os.path.join(ROOT, "markets", "prices", "model_skipped.csv")
    with open(out, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["folder", "close_date", "stage", "log"])
        for d in sorted(rows):
            for stage, log in rows[d]:
                w.writerow([d, day, stage, log])
    total = len(models())
    n = len(rows)
    print(f"隔離模型 {n} 家／有換價清單 {total} 家")
    for d in sorted(rows):
        print(f"  {d}：{'；'.join(s for s, _ in rows[d])}")
    if n:
        md = [f"本週（收盤 {day}）有 {n} 家模型換價失敗，已隔離：沿用上週版本（價格、目標價、評等），其他模型照常換價發布。",
              "", "| 模型資料夾 | 失敗階段 |", "|---|---|"]
        md += [f"| {d} | {'；'.join(s for s, _ in rows[d])} |" for d in sorted(rows)]
        md += ["", "紀錄檔在 workflow 執行紀錄（各工作的 log 群組）。修好後手動重跑 weekly-px，或等下週排程。",
               "清單也寫在 markets/prices/model_skipped.csv。"]
        os.makedirs(os.path.join(ROOT, "build", "weekly_skip"), exist_ok=True)
        open(os.path.join(ROOT, "build", "weekly_skip", "alert.md"), "w", encoding="utf-8").write("\n".join(md) + "\n")
    if total and n > LIMIT * total:
        print(f"隔離 {n} 家超過一成（{total} 家的 {LIMIT:.0%}）：視為系統性問題，本週不推 main、不發布")
        sys.exit(2)


if __name__ == "__main__":
    main()
