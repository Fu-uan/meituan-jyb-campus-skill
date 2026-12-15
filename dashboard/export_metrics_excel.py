# -*- coding: utf-8 -*-
"""把 dashboard_data.json + 榜单原始档导出为 8 个独立 Excel 文件（不生成 CSV，不含说明表）：

7 个经营类独立单表（无子 Sheet，文件与 Sheet 名对应经营宝官方导出报表）：
    经营总览_<起>_<止>.xlsx
    经营评分门店详细数据_<起>_<止>.xlsx
    评价数据_<起>_<止>.xlsx
    星级排名数据_<起>_<止>.xlsx
    星级变化数据_<起>_<止>.xlsx
    门店交易数据_<起>_<止>.xlsx
    交易分析-分新老客数据_<起>_<止>.xlsx

1 个榜单分析工作簿（含 3 个子 Sheet：各校区榜单分析 / 上榜汇总 / 月度校区榜单汇总）：
    各校区榜单分析_<起>_<止>.xlsx

用法：
    python dashboard/export_metrics_excel.py [dashboard_data.json] [输出目录] [榜单原始档.json]
不传参数时读取 config.json（begin / end / out_dir / paths.rank_raw）与 OUT_DIR/dashboard_data.json。
"""
import json
import os
import sys
import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

THIN = Side(style="thin", color="D9D2C2")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HDR_FILL = PatternFill("solid", fgColor="1C6B50")
HDR_FONT = Font(name="Microsoft YaHei", size=10.5, bold=True, color="FFFFFF")
ALT_FILL = PatternFill("solid", fgColor="F5FAF7")
TOT_FILL = PatternFill("solid", fgColor="E8F3EC")
BODY_FONT = Font(name="Microsoft YaHei", size=10, color="2C261C")
BOLD_FONT = Font(name="Microsoft YaHei", size=10, bold=True, color="1C6B50")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)


def _load_cfg():
    fp = os.environ.get("DASHBOARD_CONFIG") or os.path.join(ROOT, "config.json")
    if os.path.exists(fp):
        cfg = json.load(open(fp, encoding="utf-8"))
        out_dir = cfg.get("out_dir", "output")
        out_dir = out_dir if os.path.isabs(out_dir) else os.path.join(ROOT, out_dir)
        return cfg, out_dir
    return {}, os.path.join(ROOT, "output")


def _sheet(wb, title, headers, rows, widths, formats=None, total=None, aligns=None):
    ws = wb.create_sheet(title)
    ws.append(headers)
    for c in ws[1]:
        c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = CENTER; c.border = BORDER
    ws.row_dimensions[1].height = 30
    for ri, row in enumerate(rows, start=2):
        ws.append(row)
        for ci, c in enumerate(ws[ri], start=1):
            c.font = BODY_FONT; c.border = BORDER
            c.alignment = (aligns or {}).get(ci, LEFT)
            if formats and ci in formats:
                c.number_format = formats[ci]
            if ri % 2 == 0:
                c.fill = ALT_FILL
    if total:
        ws.append(total)
        r = ws.max_row
        for ci, c in enumerate(ws[r], start=1):
            c.font = BOLD_FONT; c.fill = TOT_FILL; c.border = BORDER
            c.alignment = (aligns or {}).get(ci, LEFT)
            if formats and ci in formats:
                c.number_format = formats[ci]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{ws.max_row}"
    return ws


def _style_wide(ws, widths):
    """大数据量 Sheet（如 9,120 行榜单宽表）的样式：批量 iter_rows，避免逐行 ws[ri] 查找。"""
    ncol = len(widths)
    for c in ws[1]:
        c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = CENTER; c.border = BORDER
    ws.row_dimensions[1].height = 30
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=ncol):
        alt = row[0].row % 2 == 0
        for cell in row:
            cell.font = BODY_FONT; cell.border = BORDER; cell.alignment = CENTER
            if alt:
                cell.fill = ALT_FILL
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(ncol)}{ws.max_row}"


def _save_single_sheet(out_dir, filename, title, headers, rows, widths, formats=None, total=None, aligns=None):
    wb = Workbook()
    wb.remove(wb.active)
    _sheet(wb, title, headers, rows, widths, formats=formats, total=total, aligns=aligns)
    out = os.path.join(out_dir, filename)
    wb.save(out)
    return out


def export(data, out_dir, rank_raw=None):
    begin, end = data["period"]
    dates = data["dates"]
    shops = data["shops"]
    kpi = data["kpi"]
    n = len(shops)
    nd = len(dates) or 1

    os.makedirs(out_dir, exist_ok=True)
    outputs = []

    MONEY = "#,##0.00"
    INT = "#,##0"
    STAR = "0.0"

    # ---------- 1. 经营总览（独立单表，一店一行） ----------
    h = ["序号", "城市", "商圈", "门店名称", "点评门店ID", "美团门店ID", "经营等级", "经营评分",
         "美团星级", "大众点评星级", "区间新增好评数", "累计评价数", "核销金额", "下单金额",
         "核销券数", "下单券数", "上榜天数", "最佳排名"]
    rows = []
    for i, s in enumerate(shops, 1):
        rows.append([i, s["city"], s["dist"], s["name"], s["id"], s["mt"], s["grade"], s["score"],
                     s["starMt"] or None, s["starDp"] or None, s["good"], s["cum"], s["redeemAmt"],
                     s["orderAmt"], s["redeemCop"], s["orderCop"], s["rankDays"], s["bestRank"]])
    total = ["合计/均", "", "", f"{n} 家", "", "", "", round(kpi["scoreAvg"], 1),
             round(kpi["starMt"], 2), round(kpi["starDp"], 2), kpi["good"], sum(s["cum"] for s in shops),
             kpi["redeemAmt"], kpi["orderAmt"], kpi["redeemCop"], kpi["orderCop"],
             sum(s["rankDays"] for s in shops), ""]
    outputs.append(_save_single_sheet(
        out_dir, f"经营总览_{begin}_{end}.xlsx", "经营总览", h, rows,
        [6, 10, 14, 30, 13, 13, 10, 9, 9, 10, 12, 11, 13, 13, 9, 9, 9, 9],
        formats={8: STAR, 9: STAR, 10: STAR, 11: INT, 12: INT, 13: MONEY, 14: MONEY, 15: INT, 16: INT,
                 17: INT, 18: INT}, total=total,
        aligns={i: CENTER for i in [1, 2, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18]}))

    # ---------- 2. 经营评分门店详细数据（独立单表） ----------
    h = ["序号", "门店名称", "点评门店ID", "美团门店ID", "城市", "经营等级", "经营评分",
         "基础信息", "商品丰富度", "服务质量", "商家经营", "附加分",
         "近30天新增差评数", "近30天IM60秒回复率（含自动回复）"]
    rows = []
    for i, s in enumerate(shops, 1):
        sub = s["sub"]
        rows.append([i, s["name"], s["id"], s["mt"], s["city"], s["grade"], s["score"],
                     sub[0], sub[1], sub[2], sub[3], sub[4], s["bad"], s["im"] or None])
    outputs.append(_save_single_sheet(
        out_dir, f"经营评分门店详细数据_{begin}_{end}.xlsx", "经营评分门店详细数据", h, rows,
        [6, 30, 13, 13, 10, 10, 10, 9, 10, 9, 9, 8, 13, 20],
        formats={7: STAR, 8: STAR, 9: STAR, 10: STAR, 11: STAR, 12: STAR, 13: INT, 14: STAR},
        aligns={i: CENTER for i in range(1, 15)}))

    # ---------- 3. 评价数据（独立单表：近 7 天评价导出 + 逐日新增好评求和 + 累计） ----------
    h = ["序号", "门店名称", "点评门店ID", "城市", "区间新增好评数", "日均新增好评",
         "近7天新增好评数", "近7天新增差评数", "累计评价数"]
    rows = []
    for i, s in enumerate(shops, 1):
        rows.append([i, s["name"], s["id"], s["city"], s["good"], round(s["good"] / nd, 2),
                     s["rev7"][0], s["rev7"][1], s["cum"]])
    total = ["合计", f"{n} 家", "", "", kpi["good"], round(kpi["good"] / nd, 2),
             sum(s["rev7"][0] for s in shops), sum(s["rev7"][1] for s in shops),
             sum(s["cum"] for s in shops)]
    outputs.append(_save_single_sheet(
        out_dir, f"评价数据_{begin}_{end}.xlsx", "评价数据", h, rows,
        [6, 30, 13, 10, 12, 11, 13, 13, 11],
        formats={5: INT, 6: "0.00", 7: INT, 8: INT, 9: INT}, total=total,
        aligns={i: CENTER for i in range(1, 10)}))

    # ---------- 4. 星级排名数据（独立单表） ----------
    h = ["序号", "门店名称", "点评门店ID", "美团门店ID", "城市", "美团星级", "大众点评星级"]
    rows = []
    for i, s in enumerate(shops, 1):
        rows.append([i, s["name"], s["id"], s["mt"], s["city"],
                     s["starMt"] or None, s["starDp"] or None])
    outputs.append(_save_single_sheet(
        out_dir, f"星级排名数据_{begin}_{end}.xlsx", "星级排名数据", h, rows,
        [6, 30, 13, 13, 10, 10, 12],
        formats={6: STAR, 7: STAR},
        aligns={i: CENTER for i in range(1, 8)}))

    # ---------- 5. 星级变化数据（独立单表：区间内逐日星级长表） ----------
    h = ["序号", "门店名称", "点评门店ID", "日期", "美团星级", "大众点评星级"]
    rows = []
    i = 0
    for s in shops:
        for di, day in enumerate(dates):
            i += 1
            rows.append([i, s["name"], s["id"], day,
                         (s["sm"][di] or None) if di < len(s["sm"]) else None,
                         (s["sd"][di] or None) if di < len(s["sd"]) else None])
    outputs.append(_save_single_sheet(
        out_dir, f"星级变化数据_{begin}_{end}.xlsx", "星级变化数据", h, rows,
        [6, 30, 13, 12, 10, 12],
        formats={5: STAR, 6: STAR},
        aligns={i: CENTER for i in range(1, 7)}))

    # ---------- 6. 门店交易数据（独立单表） ----------
    h = ["序号", "门店名称", "点评门店ID", "城市", "核销金额", "下单金额", "核销券数", "下单券数",
         "核销人数", "下单人数", "退款金额（原价）", "核销客单价"]
    rows = []
    for i, s in enumerate(shops, 1):
        rows.append([i, s["name"], s["id"], s["city"], s["redeemAmt"], s["orderAmt"], s["redeemCop"],
                     s["orderCop"], s["redeemUsr"], s["orderUsr"], s["refundAmt"],
                     round(s["redeemAmt"] / s["redeemCop"], 2) if s["redeemCop"] else 0])
    total = ["合计", f"{n} 家", "", "", kpi["redeemAmt"], kpi["orderAmt"], kpi["redeemCop"], kpi["orderCop"],
             sum(s["redeemUsr"] for s in shops), sum(s["orderUsr"] for s in shops),
             round(sum(s["refundAmt"] for s in shops), 2),
             round(kpi["redeemAmt"] / kpi["redeemCop"], 2) if kpi["redeemCop"] else 0]
    outputs.append(_save_single_sheet(
        out_dir, f"门店交易数据_{begin}_{end}.xlsx", "门店交易数据", h, rows,
        [6, 30, 13, 10, 12, 12, 9, 9, 9, 9, 13, 11],
        formats={5: MONEY, 6: MONEY, 7: INT, 8: INT, 9: INT, 10: INT, 11: MONEY, 12: MONEY}, total=total,
        aligns={i: CENTER for i in range(1, 13)}))

    # ---------- 7. 交易分析-分新老客数据（独立单表） ----------
    h = ["序号", "门店名称", "点评门店ID", "城市", "新客下单金额", "老客下单金额",
         "新客下单券数", "老客下单券数"]
    rows = []
    for i, s in enumerate(shops, 1):
        rows.append([i, s["name"], s["id"], s["city"], s["newAmt"], s["oldAmt"], s["newCop"], s["oldCop"]])
    total = ["合计", f"{n} 家", "", "", kpi["newAmt"], kpi["oldAmt"],
             sum(s["newCop"] for s in shops), sum(s["oldCop"] for s in shops)]
    outputs.append(_save_single_sheet(
        out_dir, f"交易分析-分新老客数据_{begin}_{end}.xlsx", "交易分析-分新老客数据", h, rows,
        [6, 30, 13, 10, 13, 13, 11, 11],
        formats={5: MONEY, 6: MONEY, 7: INT, 8: INT}, total=total,
        aligns={i: CENTER for i in range(1, 9)}))

    # ---------- 8. 各校区榜单分析（1 个工作簿，含 3 个子 Sheet：各校区榜单分析 / 上榜汇总 / 月度校区榜单汇总） ----------
    if not rank_raw:
        raise SystemExit("缺少榜单原始档：请在 config.json 的 paths.rank_raw 指定，或作为第 3 个参数传入")
    from ranking_analysis.all_shops import HEADER as RANK_HEADER
    from ranking_analysis.monthly_report import build_rows as build_rank_rows, build_board_summary as build_rank_summary
    rank_data = json.load(open(rank_raw, encoding="utf-8"))
    rank_rows = build_rank_rows(rank_data)
    rank_on = [r for r in rank_rows if any(isinstance(r[i], int) for i in (11, 13, 15))]
    rank_summary = build_rank_summary(rank_data)

    wb_rank = Workbook()
    wb_rank.remove(wb_rank.active)

    # 8.1 各校区榜单分析（16 列宽表）
    ws_rank = wb_rank.create_sheet("各校区榜单分析")
    ws_rank.append(RANK_HEADER)
    for r in rank_rows:
        ws_rank.append(r)
    _style_wide(ws_rank, [10, 12, 8, 10, 15, 15, 32, 20, 16, 10, 10, 10, 12, 10, 22, 10])

    # 8.2 上榜汇总
    _sheet(wb_rank, "上榜汇总", ["平台", "城市", "门店名称", "榜单名称", "城市排名", "行政区排名", "商圈排名"],
           [[r[0], r[3], r[6], r[7], r[11], r[13], r[15]] for r in rank_on],
           [10, 10, 32, 20, 10, 12, 10], aligns={i: CENTER for i in range(1, 8)})

    # 8.3 月度校区榜单汇总
    sum_hdr = ["平台", "榜单名称", "点评门店ID", "美团门店ID", "门店名称", "城市", "行政区", "商圈",
               "上榜天数", "城市最佳排名", "城市平均排名", "行政区最佳排名", "行政区平均排名",
               "商圈最佳排名", "商圈平均排名", "全维度最佳排名", "前十天数"]
    _sheet(wb_rank, "月度校区榜单汇总", sum_hdr, rank_summary,
           [10, 20, 15, 15, 32, 10, 12, 22, 10, 12, 12, 14, 14, 12, 12, 14, 10],
           formats={9: INT, 10: INT, 12: INT, 14: INT, 16: INT, 17: INT},
           aligns={i: CENTER for i in range(1, 18)})

    rank_out = os.path.join(out_dir, f"各校区榜单分析_{begin}_{end}.xlsx")
    wb_rank.save(rank_out)
    outputs.append(rank_out)

    return outputs


def main():
    cfg, out_dir = _load_cfg()
    data_fp = None
    rank_fp = None
    args = [a for a in sys.argv[1:]]
    if len(args) >= 2:
        data_fp, out_dir = args[0], args[1]
    elif len(args) == 1:
        out_dir = args[0]
    if len(args) >= 3:
        rank_fp = args[2]
    if not data_fp:
        data_fp = os.path.join(out_dir, "dashboard_data.json")
    if not os.path.exists(data_fp):
        raise SystemExit(f"找不到看板数据：{data_fp}")
    if not rank_fp:
        rp = (cfg.get("paths") or {}).get("rank_raw")
        if rp:
            rank_fp = rp if os.path.isabs(rp) else os.path.join(ROOT, rp)
    if not rank_fp or not os.path.exists(rank_fp):
        raise SystemExit(f"找不到榜单原始档：{rank_fp}（请在 config.json 的 paths.rank_raw 配置，或作为第 3 个参数传入）")
    t0 = datetime.datetime.now()
    data = json.load(open(data_fp, encoding="utf-8"))
    outputs = export(data, out_dir, rank_fp)
    elapsed = round((datetime.datetime.now() - t0).total_seconds(), 2)
    print(f"written {len(outputs)} files in {elapsed} s:")
    for fp in outputs:
        print(" -", fp)


if __name__ == "__main__":
    main()
