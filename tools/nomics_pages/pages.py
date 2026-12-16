"""五張 Nomics 閱讀頁的清單與建置：產生程式、網站路徑、成品位置。build.py、check.py、發布腳本共用。"""
import os, subprocess, sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
# (產生程式, gh-pages 上的資料夾；成品放 site/<資料夾>/index.html)
PAGES = [
    ("tokenomics", "tokenomics"),
    ("wattonomics", "wattonomics"),
    ("siliconomics", "siliconomics"),
    ("adoptonomics", "software_ai/adoptonomics"),
    ("robonomics", "physical_ai/robonomics"),
]


def build(out_dist, out_ledger):
    """把五頁產生到 out_dist/<資料夾>/index.html，數字登錄清單到 out_ledger/<名稱>.json。"""
    for name, folder in PAGES:
        html = os.path.join(out_dist, folder, "index.html")
        os.makedirs(os.path.dirname(html), exist_ok=True)
        os.makedirs(out_ledger, exist_ok=True)
        r = subprocess.run([sys.executable, os.path.join(HERE, name + ".py"), html, os.path.join(out_ledger, name + ".json")],
                           cwd=HERE, capture_output=True, text=True)
        if r.returncode != 0:
            sys.exit(f"停止：{name}.py 執行失敗\n{r.stderr}")
