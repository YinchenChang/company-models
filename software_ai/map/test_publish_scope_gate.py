#!/usr/bin/env python3
"""publish_scope_gate.py 的測試：以現行 dist/ 為底造出「站上版」與「新版」，確認該放行的放行、其餘擋下。

用法：python3 software_ai/map/test_publish_scope_gate.py（只用 Python 標準函式庫，不連網、不改任何檔案）
"""
import contextlib
import copy
import io
import json
import os
import shutil
import sys
import tempfile
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, HERE)
import publish_scope_gate as gate  # noqa: E402

TK = "NET"
ROW = '<li><a href="https://example.com/a.htm" target="_blank" rel="noopener">新出處</a>（2026-12-26）</li>'


class ScopeGate(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        with open(os.path.join(HERE, "dist", "data.json"), encoding="utf-8") as f:
            cls.data = json.load(f)
        with open(os.path.join(HERE, "dist", "index.html"), encoding="utf-8") as f:
            html = f.read()
        cls.shell, _ = gate.split_shell(html)
        cls.plan = gate.planned_models(ROOT, cls.data)

    def run_gate(self, change=None, shell=None, site_change=None):
        """站上＝現行 dist；新版＝套用 change 後的資料（shell 可改外殼，site_change 可改站上模型頁）。回傳結束碼。"""
        new = copy.deepcopy(self.data)
        if change:
            change(new)
        with tempfile.TemporaryDirectory() as t:
            site, dist = os.path.join(t, "site"), os.path.join(t, "dist")
            os.makedirs(os.path.join(site, "models"))
            os.makedirs(dist)
            for rel, src in self.plan.items():
                shutil.copyfile(src, os.path.join(site, rel))
            if site_change:
                site_change(site)
            self.write(os.path.join(site, "index.html"), self.shell, self.data)
            self.write(os.path.join(dist, "index.html"), shell or self.shell, new)
            with open(os.path.join(dist, "data.json"), "w", encoding="utf-8") as f:
                json.dump(new, f, ensure_ascii=False)
            with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
                return gate.main(["gate", os.path.join(site, "index.html"), os.path.join(dist, "data.json"),
                                  "--site", site, "--root", ROOT])

    @staticmethod
    def write(path, shell, data):
        with open(path, "w", encoding="utf-8") as f:
            f.write(shell.replace("\x00DATA\x00", json.dumps(data, ensure_ascii=False)))

    def edit_sources(self, fn):
        def change(d):
            s = d["profiles"][TK]["sections"]
            s[gate.SOURCES] = fn(s[gate.SOURCES])
        return change

    def append(self, row):
        return self.edit_sources(lambda s: s[:-len("</ol>")] + row + "</ol>")

    # ---- 放行 ----
    def test_pass_same_events_sources_float(self):
        def weekly(d):
            p = d["profiles"][TK]
            p["sections"][gate.EVENTS] = "<ul><li>新事件</li></ul>"
            p["notes"][gate.EVENTS] = ["外部：新出處"]
            self.append(ROW * 2)(d)
            m = d["models"][TK]["tp"]
            m["value"] = m["value"] * (1 + 4e-16)
            d["meta"]["built"] = "2099-01-01"
        self.assertEqual(self.run_gate(), 0)
        self.assertEqual(self.run_gate(weekly), 0)

    # ---- 擋下：模型數值 ----
    def test_block_numbers(self):
        def put(*path, value):
            def change(d):
                for k in path[:-1]:
                    d = d[k]
                d[path[-1]] = value(d[path[-1]])
            return change
        m = ("models", TK)
        cases = {
            "評等": put(*m, "rating", "value", value=lambda v: v + "x"),
            "投資建議": put(*m, "rec", "value", value=lambda v: v + "x"),
            "目標價": put(*m, "tp", "value", value=lambda v: v + 0.01),
            "目標價相對差 1e-9": put(*m, "tp", "value", value=lambda v: v * (1 + 1e-9)),
            "股價": put(*m, "price", "value", value=lambda v: v + 0.01),
            "股價日期": put(*m, "price", "date", value=lambda v: "2099-01-01"),
            "上檔空間": put(*m, "upside", "value", value=lambda v: v + 0.001),
            "小數改整數": put(*m, "tp", "value", value=int),
            "小數改文字": put(*m, "tp", "value", value=str),
            "整數": put(*m, "score", value=lambda v: v + 1),
            "版本號": put("meta", "version", value=lambda v: v + "x"),
            "少一家模型": lambda d: d["models"].pop(TK),
            "少一家公司檔案": lambda d: d["profiles"].pop(TK),
        }
        for name, change in cases.items():
            with self.subTest(name):
                self.assertEqual(self.run_gate(change), 3)

    # ---- 擋下：公司檔案其他內容與「來源」的其他改法 ----
    def test_block_profile(self):
        def other_section(d):
            s = d["profiles"][TK]["sections"]
            s[next(k for k in s if k not in (gate.EVENTS, gate.SOURCES))] += "x"

        def other_note(d):
            n = d["profiles"][TK]["notes"]
            n[next(k for k in n if k != gate.EVENTS)] = ["x"]
        first = lambda s: s[s.index("<li>"):s.index("</li>") + len("</li>")]  # noqa: E731
        cases = {
            "其他節": other_section,
            "其他節的出處標記": other_note,
            "刪舊出處": self.edit_sources(lambda s: s.replace(first(s), "", 1)),
            "改舊出處網址": self.edit_sources(lambda s: s.replace("https://", "https://x.", 1)),
            "改舊出處又新增": self.edit_sources(lambda s: s.replace("https://", "https://x.", 1)[:-5] + ROW + "</ol>"),
            "插在最前面": self.edit_sources(lambda s: s.replace("<li>", ROW + "<li>", 1)),
            "整節刪除": lambda d: d["profiles"][TK]["sections"].pop(gate.SOURCES),
            "新增列不是 https": self.append(ROW.replace("https:", "http:")),
            "新增列沒有網址": self.append("<li>目標價改為 300 美元</li>"),
            "新增列沒有日期": self.append(ROW.replace("（2026-12-26）", "")),
            "新增列夾帶程式": self.append(ROW + "<script>1</script>"),
        }
        for name, change in cases.items():
            with self.subTest(name):
                self.assertEqual(self.run_gate(change), 3)

    # ---- 擋下：外殼與模型頁 ----
    def test_block_shell_and_models(self):
        def edit_model(site):
            with open(os.path.join(site, sorted(self.plan)[0]), "a", encoding="utf-8") as f:
                f.write("x")
        self.assertEqual(self.run_gate(shell=self.shell + "<!-- x -->"), 3)
        self.assertEqual(self.run_gate(site_change=edit_model), 3)
        self.assertEqual(self.run_gate(site_change=lambda s: os.remove(os.path.join(s, sorted(self.plan)[0]))), 3)


if __name__ == "__main__":
    unittest.main()
