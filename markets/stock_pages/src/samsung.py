"""三星電子個股閱讀頁 v1.0。用法：python3 samsung.py 輸出.html 清單.json"""
import sys
from memstock import build
build("三星電子", "samsung/dist/*三星電子個股模型_v*.xlsx", "三星電子", "005930", sys.argv)
