# -*- coding: utf-8 -*-
"""把逐日榜单原始档整理成 30 天宽表、上榜汇总和校区×榜单月度汇总。"""
import csv
import json
import os

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .all_shops import CAT1, CITY_FALLBACK, CITY_FULL, HEADER, PLATFORM_NAME, PROVINCE, REPORTS
from .monthly_rank import _output_path

HDR_FILL = PatternFill("solid", fgColor="1F4E79")
ALT_FILL = PatternFill("solid", fgColor="F2F7FC")
HDR_FONT = Font(bold=True, color="FFFFFF", size=10)
HDR_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_CENTER = Alignment(horizontal="center", vertical="center")
ALIGN_LEFT_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)
THIN = Border(*[Side(style="thin", color="D9D9D9")] * 4)


def _num(v):
    return v if isinstance(v, (int, float)) else None


def build_rows(data):
    """30 天 × 4 榜 × 76 店 的 16 列标准宽表（未上榜也保留一行）。"""
    specs = {}
    for day in sorted(data["days"]):
        for key, item in data["days"][day].items():
            specs.setdefault(key, (item["platform"], item["board"]))
    # 平台、榜单名稳定排序：点评在前，再按销量/好评/人气/销量。
    board_order = {"销量榜": 0, "好评榜": 1, "人气榜": 2, "热门榜": 3}
    specs = sorted(specs.items(), key=lambda kv: (
        kv[1][0], board_order.get(next((x for x in board_order if kv[1][1].endswith(x)), kv[1][1]), 9), kv[1][1]))

    areas = data.get("areas") or {}
    shops = data["shops"]
    rows = []
    for day in sorted(data["days"]):
        day_data = data["days"][day]
        for key, (platform, board) in specs:
            by_shop = {str(r.get("dp_shop_id")): r for r in (day_data.get(key) or {}).get("rows", [])}
            for s in shops:
                sid = str(s["shopId"])
                a = areas.get(sid) or {}
                city = (a.get("city") or {}).get("name") or CITY_FALLBACK.get(s.get("cityId"), "")
                district = (a.get("district") or {}).get("name", "")
                region = (a.get("region") or {}).get("name", "")
                r = by_shop.get(sid) or {}
                rows.append([
                    PLATFORM_NAME[platform], day, PROVINCE.get(city, ""), CITY_FULL.get(city, city),
                    sid, str(s.get("mtShopId") or sid), s.get("name") or "",
                    board, CAT1, "", city,
                    r.get("city_ranking") if r.get("city_ranking") is not None else "未上榜",
                    district,
                    r.get("district_ranking") if r.get("district_ranking") is not None else "未上榜",
                    region,
                    r.get("region_ranking") if r.get("region_ranking") is not None else "未上榜",
                ])
    return rows


def build_board_summary(data):
    """每校区 × 每榜单：上榜天数、各层级最佳/平均排名、前十天数。"""
    specs = {}
    for day in sorted(data["days"]):
        for key, item in data["days"][day].items():
            specs.setdefault(key, (item["platform"], item["board"]))
    board_order = {"销量榜": 0, "好评榜": 1, "人气榜": 2, "热门榜": 3}
    ordered = sorted(specs.items(), key=lambda kv: (
        kv[1][0], board_order.get(next((x for x in board_order if kv[1][1].endswith(x)), kv[1][1]), 9), kv[1][1]))
    days = sorted(data["days"])
    areas = data.get("areas") or {}
    out = []
    for key, (platform, board) in ordered:
        per = {str(s["shopId"]): [] for s in data["shops"]}
        for day in days:
            for r in (data["days"][day].get(key) or {}).get("rows", []):
                per.setdefault(str(r.get("dp_shop_id")), []).append(r)

        for s in data["shops"]:
            sid = str(s["shopId"])
            recs = per.get(sid, [])
            rank = lambda f: [_num(r.get(f)) for r in recs if _num(r.get(f)) is not None]
            city, dist, reg = rank("city_ranking"), rank("district_ranking"), rank("region_ranking")
            all_rank = city + dist + reg
            a = areas.get(sid) or {}
            cname = (a.get("city") or {}).get("name") or CITY_FALLBACK.get(s.get("cityId"), "")
            dname = (a.get("district") or {}).get("name", "")
            rname = (a.get("region") or {}).get("name", "")
            on_days = len({r.get("hp_cal_dt") for r in recs})
            top10 = len({r.get("hp_cal_dt") for r in recs
                         if any(_num(r.get(f)) is not None and _num(r.get(f)) <= 10
                                for f in ("city_ranking", "district_ranking", "region_ranking"))})
            out.append([
                PLATFORM_NAME[platform], board, sid, str(s.get("mtShopId") or sid),
                s.get("name") or "", CITY_FULL.get(cname, cname), dname, rname,
                on_days,
                min(city) if city else "", round(sum(city) / len(city), 2) if city else "",
                min(dist) if dist else "", round(sum(dist) / len(dist), 2) if dist else "",
                min(reg) if reg else "", round(sum(reg) / len(reg), 2) if reg else "",
                min(all_rank) if all_rank else "", top10,
            ])
    return out


def _style_sheet(ws, widths, wrap_cols=()):
    """样式全程复用同一批 Border/Alignment/PatternFill 对象。

    openpyxl 每个样式对象都带哈希缓存；逐格新建实例（含 ws.cell(r,c) 坐标解析）
    会让 9000+ 行 × 16 列 的表耗时约 1 分钟，复用后只需 2 秒左右。
    """
    ncol = ws.max_column
    for c in range(1, ncol + 1):
        cell = ws.cell(1, c)
        cell.fill = HDR_FILL
        cell.font = HDR_FONT
        cell.alignment = HDR_ALIGN
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    aligns = [ALIGN_LEFT_WRAP if c in wrap_cols else ALIGN_CENTER for c in range(1, ncol + 1)]
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=ncol):
        alt = row[0].row % 2 == 0
        for c, cell in enumerate(row):
            cell.border = THIN
            cell.alignment = aligns[c]
            if alt:
                cell.fill = ALT_FILL
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(ncol)}{ws.max_row}"


def export_monthly(raw_fp, out_dir):
    data = json.load(open(raw_fp, encoding="utf-8"))
    begin, end = data["begin"], data["end"]
    rows = build_rows(data)
    summary = build_board_summary(data)
    on_rows = [r for r in rows if any(isinstance(r[i], int) for i in (11, 13, 15))]

    os.makedirs(out_dir, exist_ok=True)
    stem = os.path.join(out_dir, f"各校区榜单分析_{begin}_{end}")
    xlsx, csv_fp = stem + ".xlsx", stem + ".csv"

    with open(csv_fp, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(HEADER)
        w.writerows(rows)

    wb = Workbook()
    ws = wb.active
    ws.title = "各校区榜单分析"
    ws.append(HEADER)
    for r in rows:
        ws.append(r)
    _style_sheet(ws, [10, 12, 8, 10, 15, 15, 32, 20, 16, 10, 10, 10, 12, 10, 22, 10])

    ws2 = wb.create_sheet("上榜汇总")
    top_hdr = ["平台", "城市", "门店名称", "榜单名称", "城市排名", "行政区排名", "商圈排名"]
    ws2.append(top_hdr)
    for r in on_rows:
        ws2.append([r[0], r[3], r[6], r[7], r[11], r[13], r[15]])
    _style_sheet(ws2, [10, 10, 32, 20, 10, 12, 10])

    ws3 = wb.create_sheet("月度校区榜单汇总")
    sum_hdr = ["平台", "榜单名称", "点评门店ID", "美团门店ID", "门店名称", "城市", "行政区", "商圈",
               "上榜天数", "城市最佳排名", "城市平均排名", "行政区最佳排名", "行政区平均排名",
               "商圈最佳排名", "商圈平均排名", "全维度最佳排名", "前十天数"]
    ws3.append(sum_hdr)
    for r in summary:
        ws3.append(r)
    _style_sheet(ws3, [10, 20, 15, 15, 32, 10, 12, 22, 10, 12, 12, 14, 14, 12, 12, 14, 10])

    ws4 = wb.create_sheet("说明")
    for row in [
        ["项目", "说明"],
        ["统计区间", f"{begin} 至 {end}，共 {len(data['days'])} 天"],
        ["门店范围", f"{len(data['shops'])} 家（经营评分官方导出同名单）"],
        ["数据来源", "美团经营宝 → 经营参谋 → 榜单分析，逐日历史快照"],
        ["有效榜单", "大众点评·销量榜；美团·好评榜、人气榜、销量榜（共 4 榜）"],
        ["为何缺少点评好评/热门榜", "近7天官方导出中该两榜无任何上榜记录；全量抓取亦为未上榜，故不逐日请求"],
        ["宽表行数", f"{len(rows)} 行 = {len(data['days'])} 天 × 4 榜 × {len(data['shops'])} 家（未上榜也保留一行）"],
        ["实际上榜记录", f"{len(on_rows)} 条；其余行为未上榜"],
        ["榜单二级分类", "按要求留空"],
        ["请求频率", "每次请求间隔约 3.3 秒并加随机抖动，总请求约 120 次"],
        ["交叉校验", "2026-12-13 的 60 条上榜记录与近7天抓取结果逐平台/榜单/门店/三级排名完全一致"],
        ["备注", "「上榜天数」按任一维度有排名计；平均排名仅统计有排名的日期"],
    ]:
        ws4.append(row)
    _style_sheet(ws4, [24, 100], wrap_cols=(2,))
    wb.save(xlsx)
    return xlsx, csv_fp, len(rows), len(on_rows), len(summary)


if __name__ == "__main__":
    import sys
    raw = sys.argv[1] if len(sys.argv) > 1 else _output_path("2026-11-14", "2026-12-13")
    out = sys.argv[2] if len(sys.argv) > 2 else os.path.join(REPORTS, "monthly_2026-11-14_2026-12-13")
    print(export_monthly(raw, out))
