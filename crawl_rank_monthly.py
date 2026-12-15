# -*- coding: utf-8 -*-
"""按 config.json 的起止日期抓取多校区榜单 30 天逐日快照（断点续跑）。

用法：
    python crawl_rank_monthly.py
输出：
    ranking_analysis/reports/all_shops_raw_<begin>_<end>_daily.json
"""
import datetime
import json
import os
import sys

ROOT = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, ROOT)

from openpyxl import load_workbook
from ranking_analysis.all_shops import resolve_shops
from ranking_analysis.monthly_rank import crawl_days


def _load_config():
    fp = os.environ.get("DASHBOARD_CONFIG") or os.path.join(ROOT, "config.json")
    if not os.path.exists(fp):
        raise SystemExit("缺少 config.json：请复制 config/config.example.json 为 config.json")
    cfg = json.load(open(fp, encoding="utf-8"))
    base = lambda x: x if os.path.isabs(x) else os.path.join(ROOT, x)
    return cfg, {k: base(v) for k, v in cfg["paths"].items()}


def load_shop_ids(paths):
    roster_fp = os.path.join(ROOT, "ranking_analysis", "shops.json")
    if os.path.exists(roster_fp):
        roster = json.load(open(roster_fp, encoding="utf-8"))
        return [str(s["shopId"]) for s in roster]
    wb = load_workbook(paths["score"], read_only=True, data_only=True)
    ws = wb.worksheets[0]
    ids = [str(r[0]).strip() for r in ws.iter_rows(min_row=2, values_only=True) if r and r[0]]
    wb.close()
    return ids


def main():
    cfg, paths = _load_config()
    begin = cfg.get("begin", "2026-11-14")
    end = cfg.get("end") or (datetime.date.fromisoformat(begin) + datetime.timedelta(days=29)).isoformat()
    ids = load_shop_ids(paths)
    print("目标门店数", len(ids))
    shops, unknown = resolve_shops(",".join(ids))
    print("解析到", len(shops), "unknown", unknown)
    print("开始逐日抓取（每请求约 %.1f 秒，支持断点续跑）" % float(cfg.get("rank_sleep", 3.3)))
    crawl_days(begin, end, shops=shops, sleep=float(cfg.get("rank_sleep", 3.3)), probe_skipped=False)


if __name__ == "__main__":
    main()
