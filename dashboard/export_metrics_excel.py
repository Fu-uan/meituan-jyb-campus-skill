# -*- coding: utf-8 -*-
"""把 dashboard_data.json 导出为「各校区经营数据_<起>_<止>.xlsx」，
按指标分 Sheet：经营总览 / 经营评分 / 评价与星级 / 交易与核销 / 榜单表现 / 榜单汇总 / 说明。

用法：
    python dashboard/export_metrics_excel.py [dashboard_data.json] [输出目录]
不传参数时读取 config.json（begin / end / out_dir）与 OUT_DIR/dashboard_data.json。
"""
import json
import os
import sys
import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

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


def export(data, out_dir):
    begin, end = data["period"]
    shops = data["shops"]
    boards = data["boards"]
    bstats = data["boardStats"]
    kpi = data["kpi"]
    n = len(shops)

    wb = Workbook()
    wb.remove(wb.active)

    MONEY = "#,##0.00"
    INT = "#,##0"
    STAR = "0.0"

    # ---------- 1. 经营总览 ----------
    h = ["序号", "城市", "商圈", "门店名称", "点评门店ID", "美团门店ID", "经营等级", "经营评分",
         "美团星级", "大众点评星级", "区间新增好评数", "累计评价数", "核销金额", "下单金额",
         "核销券数", "下单券数", "上榜天数", "最佳排名"]
    rows = []
    for i, s in enumerate(shops, 1):
        rows.append([i, s["city"], s["dist"], s["name"], s["id"], s["mt"], s["grade"], s["score"],
                     s["starMt"] or None, s["starDp"] or None, s["good"], s["cum"], s["redeemAmt"], s["orderAmt"],
                     s["redeemCop"], s["orderCop"], s["rankDays"], s["bestRank"]])
    total = ["合计/均", "", "", f"{n} 家", "", "", "", round(kpi["scoreAvg"], 1),
             round(kpi["starMt"], 2), round(kpi["starDp"], 2), kpi["good"], sum(s["cum"] for s in shops),
             kpi["redeemAmt"], kpi["orderAmt"], kpi["redeemCop"], kpi["orderCop"],
             sum(s["rankDays"] for s in shops), ""]
    _sheet(wb, "经营总览", h, rows,
           [6, 10, 14, 30, 13, 13, 10, 9, 9, 10, 12, 11, 13, 13, 9, 9, 9, 9],
           formats={8: STAR, 9: STAR, 10: STAR, 11: INT, 12: INT, 13: MONEY, 14: MONEY, 15: INT, 16: INT,
                    17: INT, 18: INT}, total=total,
           aligns={i: CENTER for i in [1, 2, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18]})

    # ---------- 2. 经营评分 ----------
    h = ["序号", "门店名称", "点评门店ID", "城市", "经营等级", "经营评分总分", "基础信息", "商品丰富度",
         "服务质量", "商家经营", "附加分", "区间新增差评数", "IM 60秒回复率"]
    rows = []
    for i, s in enumerate(shops, 1):
        sub = s["sub"]
        rows.append([i, s["name"], s["id"], s["city"], s["grade"], s["score"], sub[0], sub[1], sub[2],
                     sub[3], sub[4], s["bad"], s["im"] or None])
    _sheet(wb, "经营评分", h, rows, [6, 30, 13, 10, 10, 11, 9, 10, 9, 9, 8, 12, 13],
           formats={6: STAR, 7: STAR, 8: STAR, 9: STAR, 10: STAR, 11: STAR, 12: INT, 13: STAR},
           aligns={i: CENTER for i in range(1, 14)})

    # ---------- 3. 评价与星级 ----------
    h = ["序号", "门店名称", "点评门店ID", "城市", "美团星级", "大众点评星级", "区间新增好评数",
         "日均新增好评", "近7天新增好评数", "区间新增差评数", "累计评价数"]
    rows = []
    for i, s in enumerate(shops, 1):
        rows.append([i, s["name"], s["id"], s["city"], s["starMt"] or None, s["starDp"] or None, s["good"],
                     round(s["good"] / 30, 2), s["rev7"][0], s["bad"], s["cum"]])
    _sheet(wb, "评价与星级", h, rows, [6, 30, 13, 10, 9, 11, 12, 11, 13, 11, 10],
           formats={5: STAR, 6: STAR, 7: INT, 8: "0.00", 9: INT, 10: INT, 11: INT},
           aligns={i: CENTER for i in range(1, 12)})

    # ---------- 4. 交易与核销 ----------
    h = ["序号", "门店名称", "点评门店ID", "城市", "核销金额", "下单金额", "核销券数", "下单券数",
         "核销人数", "下单人数", "退款金额", "核销客单价", "新客下单金额", "老客下单金额", "新客券数", "老客券数"]
    rows = []
    for i, s in enumerate(shops, 1):
        rows.append([i, s["name"], s["id"], s["city"], s["redeemAmt"], s["orderAmt"], s["redeemCop"],
                     s["orderCop"], s["redeemUsr"], s["orderUsr"], s["refundAmt"],
                     round(s["redeemAmt"] / s["redeemCop"], 2) if s["redeemCop"] else 0,
                     s["newAmt"], s["oldAmt"], s["newCop"], s["oldCop"]])
    total = ["合计", f"{n} 家", "", "", kpi["redeemAmt"], kpi["orderAmt"], kpi["redeemCop"], kpi["orderCop"],
             sum(s["redeemUsr"] for s in shops), sum(s["orderUsr"] for s in shops),
             round(sum(s["refundAmt"] for s in shops), 2),
             round(kpi["redeemAmt"] / kpi["redeemCop"], 2) if kpi["redeemCop"] else 0,
             kpi["newAmt"], kpi["oldAmt"], sum(s["newCop"] for s in shops), sum(s["oldCop"] for s in shops)]
    _sheet(wb, "交易与核销", h, rows, [6, 30, 13, 10, 12, 12, 9, 9, 9, 9, 11, 11, 13, 13, 9, 9],
           formats={5: MONEY, 6: MONEY, 7: INT, 8: INT, 9: INT, 10: INT, 11: MONEY, 12: MONEY,
                    13: MONEY, 14: MONEY, 15: INT, 16: INT}, total=total,
           aligns={i: CENTER for i in [1, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16]})

    # ---------- 5. 榜单表现（门店 × 榜单，长表） ----------
    h = ["序号", "门店名称", "城市", "经营等级", "榜单", "上榜天数", "最佳排名",
         "商圈最佳排名", "商圈平均排名", "城市最佳排名", "城市平均排名"]
    rows = []
    i = 0
    for s in shops:
        for x in s["rb"]:
            if not x.get("d"):
                continue
            i += 1
            rows.append([i, s["name"], s["city"], s["grade"], boards[x["b"]]["label"], x["d"],
                         x.get("best"), x.get("bd"), x.get("ad"), x.get("bc"), x.get("ac")])
    _sheet(wb, "榜单表现", h, rows, [6, 30, 10, 9, 16, 9, 9, 11, 11, 11, 11],
           formats={6: INT, 7: INT, 8: INT, 9: STAR, 10: INT, 11: STAR},
           aligns={i: CENTER for i in range(1, 12)})

    # ---------- 6. 榜单汇总 ----------
    h = ["榜单", "平台", "榜单名称", "上榜校区数", "上榜记录数", "平均上榜天数", "最佳排名（最优）"]
    rows = []
    for bi, b in enumerate(boards):
        st = bstats[bi]
        bests = [x["best"] for s in shops for x in s["rb"] if x["b"] == bi and x.get("best") is not None]
        rows.append([b["label"], b["platform"], b["name"], st["shops"], st["records"], st["avgDays"],
                     min(bests) if bests else None])
    total = ["合计", "", "", kpi["rankShops"], kpi["rankRecords"], "", ""]
    _sheet(wb, "榜单汇总", h, rows, [16, 10, 14, 11, 11, 12, 14],
           formats={4: INT, 5: INT, 6: STAR, 7: INT}, total=total,
           aligns={i: CENTER for i in range(1, 8)})

    # ---------- 7. 说明 ----------
    ws = wb.create_sheet("说明")
    lines = [
        ("文件", f"各校区经营数据_{begin}_{end}.xlsx"),
        ("统计区间", f"{begin} ～ {end}（{len(data['dates'])} 天）"),
        ("门店范围", f"{n} 家（经营评分名单口径）"),
        ("生成时间", datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("", ""),
        ("Sheet 说明", ""),
        ("经营总览", "一店一行：经营评分 / 等级、美团 & 点评星级、区间新增好评、累计评价、核销与下单、上榜汇总"),
        ("经营评分", "经营评分总分与五维分项（基础信息 / 商品丰富度 / 服务质量 / 商家经营 / 附加分）、差评数、IM 回复率"),
        ("评价与星级", "美团星级、大众点评星级、区间新增好评（逐日求和）、日均、近 7 天、差评、累计评价数"),
        ("交易与核销", "区间核销金额 / 下单金额 / 券数 / 人数 / 退款 / 客单价 / 新老客拆分"),
        ("榜单表现", "门店 × 榜单长表：上榜天数、最佳排名、商圈 / 城市排名"),
        ("榜单汇总", "4 个有效榜单的上榜校区数、记录数、平均上榜天数、最佳排名最优值"),
        ("", ""),
        ("口径说明", ""),
        ("新增好评数", "取「评价统计」接口逐日真实条数求和；经营评分导出里的「近 30 天内新增好评数」是评分项得分（封顶 15），未采用"),
        ("累计评价数", "官方无「累计好评数」字段，取最新一天累计评价数"),
        ("经营评分 / 星级", "官方报表快照，非区间均值；星级均值为有星级门店的算术平均"),
        ("核销 / 下单", "76 家统一口径汇总；交易与星级原始导出覆盖 78 家，已按经营评分名单过滤"),
        ("榜单", "4 个有效榜（大众点评·销量榜、美团·好评榜、美团·人气榜、美团·销量榜）；16 列明细与上榜记录见另一本《各校区榜单分析》工作簿"),
        ("", ""),
        ("生成方式", "python dashboard/export_metrics_excel.py（读取 dashboard_data.json）"),
    ]
    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 110
    for r, (k, v) in enumerate(lines, 1):
        ws.cell(row=r, column=1, value=k).font = BOLD_FONT if k else BODY_FONT
        c = ws.cell(row=r, column=2, value=v)
        c.font = BODY_FONT
        c.alignment = Alignment(vertical="top", wrap_text=True)
        ws.cell(row=r, column=1).alignment = Alignment(vertical="top")
    ws.sheet_view.showGridLines = False

    os.makedirs(out_dir, exist_ok=True)
    out = os.path.join(out_dir, f"各校区经营数据_{begin}_{end}.xlsx")
    wb.save(out)
    return out


def main():
    cfg, out_dir = _load_cfg()
    data_fp = None
    args = [a for a in sys.argv[1:]]
    if len(args) >= 2:
        data_fp, out_dir = args[0], args[1]
    elif len(args) == 1:
        out_dir = args[0]
    if not data_fp:
        data_fp = os.path.join(out_dir, "dashboard_data.json")
    if not os.path.exists(data_fp):
        raise SystemExit(f"找不到看板数据：{data_fp}")
    t0 = datetime.datetime.now()
    data = json.load(open(data_fp, encoding="utf-8"))
    out = export(data, out_dir)
    print("written", out, "in", round((datetime.datetime.now() - t0).total_seconds(), 2), "s")


if __name__ == "__main__":
    main()
