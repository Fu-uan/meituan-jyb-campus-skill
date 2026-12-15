# -*- coding: utf-8 -*-
"""榜单分析 Excel 生成器。

用法：
    D:\\Python\\python.exe ranking_analysis/excel_generator.py
    D:\\Python\\python.exe ranking_analysis/excel_generator.py 1449960292 2026-12-07 2026-12-13

不带参数时读 config/main_config.json 的门店列表与日期范围（取第一家门店）。
输出：ranking_analysis/reports/榜单分析_<门店名>_<shopId>_<起>_<止>.xlsx
"""

import os
import sys
import json

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment


def load_shop_name(shop_id):
    try:
        mp = json.load(open(os.path.join(ROOT, "tuiguangtong", "shop_mapping.json"), encoding="utf-8"))
        for s in mp.get("shops", []):
            for i in s.get("ids", []):
                if str(i.get("id")) == str(shop_id):
                    return s.get("name", f"门店{shop_id}")
    except Exception:
        pass
    return f"门店{shop_id}"


def load_default():
    cfg = json.load(open(os.path.join(ROOT, "config", "main_config.json"), encoding="utf-8"))
    shops = cfg.get("门店列表") or []
    dr = cfg.get("日期范围") or {}
    return (str(shops[0]) if shops else ""), dr.get("begin", ""), dr.get("end", "")


HDR_FILL = PatternFill("solid", fgColor="1F4E79")
HDR_FONT = Font(bold=True, color="FFFFFF", size=11)
STRIPE = PatternFill("solid", fgColor="F2F7FC")


def style_header(ws, row=1, ncol=None):
    ncol = ncol or ws.max_column
    for c in range(1, ncol + 1):
        cell = ws.cell(row, c)
        cell.fill = HDR_FILL
        cell.font = HDR_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")


def build(data, shop_name, out_path):
    shop_id = data["shop"]
    begin, end = data["date"].split(",")

    wb = Workbook()

    # --- Sheet1 榜单概况 ---
    ws = wb.active
    ws.title = "榜单概况"
    ws["A1"] = f"榜单分析 · {shop_name}（{shop_id}）"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = f"统计周期：{begin} 至 {end}（近7天）　榜单数据日期：{end}"
    ws["A2"].font = Font(size=10, color="808080")
    ws.append([])

    # 层级名以第一份榜单的卡片为准
    levels = []
    for it in data["ranks"].values():
        for c in it.get("cards") or []:
            if c.get("name") not in levels:
                levels.append(c.get("name"))
    hdr = ["榜单类型"]
    for lv in levels:
        hdr += [lv, f"{lv}·7天前"]
    ws.append(hdr)
    style_header(ws, 4, len(hdr))

    for rank, it in data["ranks"].items():
        by = {c.get("name"): c for c in it.get("cards") or []}
        row = [rank]
        for lv in levels:
            c = by.get(lv) or {}
            row += [c.get("value", "-"), c.get("subValue", "-")]
        ws.append(row)

    ws.append([])
    ws.append(["说明：未上榜 = 本店未进入该层级前30名；地区未成榜 = 该层级暂未形成榜单。"])
    ws.cell(ws.max_row, 1).font = Font(size=9, color="C00000")
    for col, w in zip("ABCDEFGHI", [18, 20, 16, 22, 16, 24, 16, 20, 16]):
        ws.column_dimensions[col].width = w

    # --- 各层级详情 ---
    def pick_rows(it, lv):
        """层级名在卡片与表格里可能不完全一致（深圳 vs 深圳市），做模糊匹配。"""
        tables = it.get("tables") or {}
        if lv in tables:
            return tables[lv] or []
        for k, v in tables.items():
            if k == lv or k.startswith(lv) or lv.startswith(k):
                return v or []
        return []

    for lv in levels:
        safe = lv.replace("/", "-").replace("\\", "-").replace("*", "").replace("?", "").replace("[", "").replace("]", "").replace(":", "-")
        ws = wb.create_sheet(f"榜单详情-{safe}"[:31])
        ws.append(["榜单类型", "排名", "门店名称", "指数", "门店ID"])
        style_header(ws, 1, 5)
        r = 2
        for rank, it in data["ranks"].items():
            rows = pick_rows(it, lv)
            for row in rows:
                ws.append(
                    [rank, row.get("ranking"), row.get("shop_name"), row.get("score_desc"), row.get("dp_shop_id")]
                )
                if r % 2 == 0:
                    for c in range(1, 6):
                        ws.cell(r, c).fill = STRIPE
                r += 1
            if not rows:
                ws.append([rank, "-", "（该层级暂无榜单）", "-", "-"])
                r += 1
        for c, w in zip("ABCDE", [18, 8, 42, 22, 18]):
            ws.column_dimensions[c].width = w

    # --- 说明 ---
    ws = wb.create_sheet("说明")
    for row in [
        ["字段", "说明"],
        ["数据来源", "美团经营宝 → 经营参谋 → 榜单分析（advice-ranking-analysis.html）"],
        ["接口", "e.dianping.com/gateway/adviser/data，pageType=shopRankDataInfo"],
        ["平台", "platform=2（美团）；榜单接口传 0 会返回空"],
        ["层级", " / ".join(levels)],
        ["指数口径", "销量榜=热销指数；好评榜=好评人数；人气榜=人气指数"],
        ["未上榜", "本店未进入该层级前30名"],
        ["地区未成榜", "该商圈/片区层级暂未形成榜单"],
    ]:
        ws.append(row)
    style_header(ws, 1, 2)
    for c, w in zip("AB", [14, 86]):
        ws.column_dimensions[c].width = w

    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    wb.save(out_path)
    return out_path


def main():
    if len(sys.argv) >= 4:
        shop, begin, end = sys.argv[1], sys.argv[2], sys.argv[3]
    else:
        shop, begin, end = load_default()
    if not (shop and begin and end):
        print("缺少门店ID或日期范围：请改 config/main_config.json，或按 门店ID 开始日期 结束日期 传参")
        return

    from ranking_analysis.client import collect

    data = collect(shop, begin, end)
    if not data["ranks"]:
        print("未采集到榜单数据")
        return

    # 原始数据落盘，Excel 出错时无需重新采集
    raw_dir = os.path.join(ROOT, "ranking_analysis", "reports")
    os.makedirs(raw_dir, exist_ok=True)
    raw_fp = os.path.join(raw_dir, f"raw_{shop}_{begin}_{end}.json")
    json.dump(data, open(raw_fp, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print("原始数据:", raw_fp)

    name = load_shop_name(shop)
    out = os.path.join(
        ROOT, "ranking_analysis", "reports", f"榜单分析_{name}_{shop}_{begin}_{end}.xlsx"
    )
    build(data, name, out)
    print("已生成:", out)


if __name__ == "__main__":
    main()
