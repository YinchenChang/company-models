#!/usr/bin/env python3
"""列出 repo 內的現行模型 Excel（一行一個路徑）。規則：
- 各層 dist/ 頂層的 xlsx（不含 _待刪除／、archive／、legacy*／）；
- wattonomics、siliconomics 取 model/CURRENT 指向的檔；
- openai、anthropic、zhipu 的 model/ 與 dist/ 是同一份，只列 dist/。
用法：python3 tools/textdb/current_models.py
"""
import os
import subprocess

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))


def main():
    out = subprocess.run(['git', '-c', 'core.quotepath=false', 'ls-files'], cwd=ROOT, capture_output=True, text=True, check=True).stdout.splitlines()
    res = []
    for p in out:
        if not p.lower().endswith('.xlsx'):
            continue
        if any(k in p for k in ('_待刪除/', '/archive/', '/legacy', '/reference/', '/docs/', '/out/')) or p.startswith('docs/') or p.startswith('tools/'):
            continue
        d = os.path.dirname(p)
        if os.path.basename(d) == 'dist':
            res.append(p)
    for layer in ('wattonomics', 'siliconomics'):
        cur = open(os.path.join(ROOT, layer, 'model', 'CURRENT'), encoding='utf-8').read().strip()
        res.append(f'{layer}/model/{cur}')
    print('\n'.join(sorted(res)))


if __name__ == '__main__':
    main()
