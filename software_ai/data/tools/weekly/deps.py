"""列出「上游沿用上週、所以本家也必須沿用上週」的公司。

targets.json 的 pre 是建置前要先重建的上游（例：Zscaler 讀 CrowdStrike 現行成品的目標價）。
某家上游在每週換價中建置或核對未過而沿用上週成品時，下游若交付本週成品，
就會引用一個沒有交付的上游目標價。此程式讀已沿用上週的清單，印出因此也要沿用上週的下游（含遞移）。

用法：python3 deps.py <已沿用上週清單檔> [targets.json]
"""
import json
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))


def dependents(failed, targets):
    failed = set(failed)
    add = []
    changed = True
    while changed:
        changed = False
        for s, v in sorted(targets.items()):
            if s not in failed and any(u in failed for u in v.get("pre", [])):
                failed.add(s)
                add.append(s)
                changed = True
    return add


def main():
    failed = [l.strip() for l in open(sys.argv[1], encoding="utf-8") if l.strip()]
    tp = sys.argv[2] if len(sys.argv) > 2 else os.path.join(HERE, "targets.json")
    targets = json.load(open(tp, encoding="utf-8"))["targets"]
    for s in dependents(failed, targets):
        print(s)


if __name__ == "__main__":
    main()
