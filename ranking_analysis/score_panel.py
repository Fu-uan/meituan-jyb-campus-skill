# -*- coding: utf-8 -*-
"""经营评分盘点（以经营宝「经营评分门店详细数据」官方导出为准）。

背景（实测 2026-12-14）：
  - 官方导出（经营评分页 → 导出）只有 76 家；账号 queryShopsV2 全量 85 家，差 9 家（见「未纳入的9家」页）。
  - queryShopsV2 里的 `score` 字段**不是**经营评分总分（同为 76 家，score 均值 82.6/区间 0~91，
    官方总分均值 69/区间 43~100，如龙岗东大街 score=86 而官方 100 金牌），不要拿它当经营评分。
  - 官方导出里的「近30天交易验券金额 / 优惠码核销实付金额」是**评分得分项**（小数值），不是真实金额。

用法：
  python -m ranking_analysis.score_panel "<导出的xlsx>" "<输出xlsx>"
"""
import json
import os
import sys

from .all_shops import CITY_FALLBACK, load_roster

STAR_COL = "大众点评星级"
STAR_MT = "美团星级"
STAR_DP = "点评星级"


def load_export(fp):
    from openpyxl import load_workbook
    ws = load_workbook(fp, data_only=True).active
    rows = list(ws.iter_rows(values_only=True))
    hdr = [h for h in rows[0]]
    data = []
    for r in rows[1:]:
        if not r or not r[0]:
            continue
        data.append({h: v for h, v in zip(hdr, r) if h})
    return data


def default_star():
    """在 data/exports 里找「星级排名数据…20261213…」最新导出。"""
    import glob
    base = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "data", "exports")
    cands = sorted(glob.glob(os.path.join(base, "星级排名数据*.xlsx")))
    return cands[-1] if cands else None


def num(v):
    if v in (None, "", "-"):
        return None
    try:
        f = float(v)
        return int(f) if f.is_integer() else f
    except Exception:
        return v


def load_star(fp):
    """经营宝「星级排名数据」导出：门店ID/门店名称/美团星级/大众点评点评星级/变化。没有就返回 {}。"""
    if not fp or not os.path.exists(fp):
        return {}
    from openpyxl import load_workbook
    ws = load_workbook(fp, data_only=True).active
    rows = [r for r in ws.iter_rows(values_only=True) if any(x not in (None, "") for x in r)]
    hdr = [str(h).strip() if h else "" for h in rows[0]]

    def g(d, *names):
        for n in names:
            if n in d and d[n] not in (None, ""):
                return d[n]
        return ""

    out = {}
    for r in rows[1:]:
        d = dict(zip(hdr, r))
        sid = str(g(d, "门店ID", "点评门店id")).strip()
        try:
            out[sid] = (float(str(g(d, "美团星级")).replace("星", "") or 0),
                        float(str(g(d, "大众点评点评星级", "点评星级")).replace("星", "") or 0))
        except Exception:
            out[sid] = ("", "")
    return out


def build(export_fp, out_fp, star_fp=None):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    data = load_export(export_fp)
    roster = {s["shopId"]: s for s in load_roster()}
    star = load_star(star_fp or default_star())
    ex_ids = {str(d["点评门店ID"]).strip() for d in data}

    cols = ["序号", "点评门店ID", "美团门店ID", "门店名称", "门店城市", "门店等级", "经营评分总分",
            "基础信息", "商品丰富度", "服务质量", "商家经营", "附加分",
            "近30天内新增好评数", "近30天内新增差评数", "近30天IM60秒回复率（含自动回复）",
            STAR_MT, STAR_DP]
    wb = Workbook()
    ws = wb.active
    ws.title = "经营评分"
    ws.append(cols)

    city_name = {7: "深圳市", 4: "广州市", 206: "珠海市", 208: "佛山市", 209: "江门市", 219: "东莞市", 220: "中山市", 3508: "佛山市"}
    rows = sorted(data, key=lambda d: -float(d.get("经营评分总分") or 0))
    for i, d in enumerate(rows, 1):
        sid = str(d["点评门店ID"]).strip()
        r = roster.get(sid, {})
        ws.append([i, sid, str(d["美团门店ID"]).strip(), d["门店名称"], d["门店城市"], d["门店等级"],
                   num(d["经营评分总分"]), num(d["基础信息"]), num(d["商品丰富度"]), num(d["服务质量"]),
                   num(d["商家经营"]), num(d["附加分"]), num(d["近30天内新增好评数"]), num(d["近30天内新增差评数"]),
                   num(d.get("近30天IM60秒回复率 （含自动回复）")),
                   (star.get(sid) or ("", ""))[0], (star.get(sid) or ("", ""))[1]])

    hdr_fill = PatternFill("solid", fgColor="1F4E79")
    thin = Border(*[Side(style="thin", color="D9D9D9")] * 4)
    for c in range(1, len(cols) + 1):
        cell = ws.cell(1, c)
        cell.fill = hdr_fill
        cell.font = Font(bold=True, color="FFFFFF", size=10)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i in range(2, ws.max_row + 1):
        for c in range(1, len(cols) + 1):
            cell = ws.cell(i, c)
            cell.border = thin
            cell.alignment = Alignment(horizontal="center", vertical="center")
        if i % 2 == 0:
            for c in range(1, len(cols) + 1):
                ws.cell(i, c).fill = PatternFill("solid", fgColor="F2F7FC")
    for i, w in enumerate([6, 16, 14, 34, 10, 10, 12, 10, 12, 10, 10, 8, 14, 14, 20, 10, 10], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{ws.max_row}"

    # 未纳入的 9 家
    ws2 = wb.create_sheet("未纳入的9家")
    h2 = ["点评门店ID", "门店名称", "城市", "商圈", STAR_MT, STAR_DP, "可能原因"]
    ws2.append(h2)
    miss = [s for s in load_roster() if s["shopId"] not in ex_ids]
    for s in miss:
        name = s["name"]
        if "高中辅导" in name:
            why = "广州高中辅导线，未进经营评分导出（星级/交易/评价也没有）"
        elif s["shopId"] in ("1031789362755403", "1031794326031444"):
            why = "在星级导出里，但不在经营评分导出里（星级/交易/评价均为 0）"
        elif not s.get("score"):
            why = "经营宝未开通/无经营数据（星级/交易/评价/经营评分导出均无该店）"
        else:
            why = "无任何官方经营数据导出（星级/交易/评价/经营评分均无该店），疑新店未开通"
        ws2.append([s["shopId"], s.get("officialName") or name, city_name.get(s.get("cityId"), ""), s.get("region", ""),
                    (star.get(s["shopId"]) or ("", ""))[0], (star.get(s["shopId"]) or ("", ""))[1], why])
    for c in range(1, len(h2) + 1):
        cell = ws2.cell(1, c)
        cell.fill = hdr_fill
        cell.font = Font(bold=True, color="FFFFFF", size=10)
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for i in range(2, ws2.max_row + 1):
        for c in range(1, len(h2) + 1):
            ws2.cell(i, c).border = thin
            ws2.cell(i, c).alignment = Alignment(horizontal="center", vertical="center")
    for i, w in enumerate([16, 34, 10, 14, 10, 10, 44], 1):
        ws2.column_dimensions[get_column_letter(i)].width = w

    ws3 = wb.create_sheet("说明")
    tot_high = sum(float(d["近30天内新增好评数"] or 0) for d in data)
    tot_low = sum(float(d["近30天内新增差评数"] or 0) for d in data)
    notes = [
        ["项目", "说明"],
        ["数据来源", "用户从经营宝「经营评分」页直接导出：经营评分门店详细数据-*.xlsx（本表为二次整理）"],
        ["门店数", f"官方经营评分导出 {len(data)} 家；星级导出 {len(star)} 家（78 = 85 − 7 无数据店）；账号全量 85 家"],
        ["未纳入9家", "广州高中辅导 4（广图/市二宫/岗顶/中山七路）、无数据 4（南山棕榈园/南屏/沙井/乐从万民金海城）、宝安沙井天悦荟 1"],
        ["经营评分总分", "以官方导出「经营评分总分」为准（43~100，均分 69；金牌10/银牌7/铜牌22/暂无等级37）"],
        ["口径纠正", "queryShopsV2 的 score 字段≠经营评分总分（同为 76 家均值 82.6，龙岗东大街 score=86 而官方 100 金牌），已废弃该列"],
        [STAR_MT + " / " + STAR_DP, "取自经营宝「星级排名数据」导出（78 家）；实测 queryShopsV2 的 fiveScore 恒等于点评星级（78/78），不是美团星级"],
        ["新增好评/差评", f"官方「近30天内新增」口径；76 家合计 好评 {tot_high:.0f} / 差评 {tot_low:.0f}"],
        ["交易验券金额等", "官方导出中该列为经营评分**得分项**（小数），不是真实核销金额；真实核销金额需另走交易分析接口"],
    ]
    for row in notes:
        ws3.append(row)
    for c in range(1, 3):
        cell = ws3.cell(1, c)
        cell.fill = hdr_fill
        cell.font = Font(bold=True, color="FFFFFF")
    ws3.column_dimensions["A"].width = 18
    ws3.column_dimensions["B"].width = 100

    wb.save(out_fp)
    return out_fp, len(data), len(miss)


if __name__ == "__main__":
    if len(sys.argv) < 2:
        raise SystemExit("用法: python ranking_analysis/score_panel.py <官方导出经营评分门店详细数据.xlsx> [输出路径.xlsx]")
    src = sys.argv[1]
    out = sys.argv[2] if len(sys.argv) > 2 else os.path.join(
        os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "reports", "各校区经营评分_76校区_官方导出口径.xlsx")
    print(build(src, out))
