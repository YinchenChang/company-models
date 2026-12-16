"""重新產生五張 Nomics 閱讀頁，寫進 site/ 與 ledger/（用法：python3 tools/nomics_pages/build.py）。
產生後要做的事見 README：獨立核對文字與數字、提交、發布。"""
import os
from pages import HERE, PAGES, build

build(os.path.join(HERE, "site"), os.path.join(HERE, "ledger"))
for name, folder in PAGES:
    print(f"已產生 site/{folder}/index.html、ledger/{name}.json")
