"""SK 海力士個股閱讀頁 v1.0。用法：python3 skhynix.py 輸出.html 清單.json"""
import sys
from memstock import build
build("SK 海力士", "skhynix/dist/*SK海力士個股模型_v*.xlsx", "SK 海力士", "000660", sys.argv)
