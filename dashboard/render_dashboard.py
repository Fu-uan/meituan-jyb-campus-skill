# -*- coding: utf-8 -*-
"""把 output/dashboard_data.json 注入 dashboard_template.html，生成单文件看板。"""
import os

BASE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(BASE)
OUT_DIR = os.path.join(ROOT, "output")
tpl = open(os.path.join(BASE, "dashboard_template.html"), encoding="utf-8").read()
data = open(os.path.join(OUT_DIR, "dashboard_data.json"), encoding="utf-8").read()
assert "/*__DATA__*/" in tpl
assert "</script" not in data.lower()
out = tpl.replace("/*__DATA__*/", data)
os.makedirs(OUT_DIR, exist_ok=True)
fp = os.path.join(OUT_DIR, "校区经营看板.html")
open(fp, "w", encoding="utf-8").write(out)
print("written", fp, os.path.getsize(fp))
