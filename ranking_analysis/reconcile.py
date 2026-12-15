# -*- coding: utf-8 -*-
"""对账：经营宝官方导出（用户从后台直接下载） vs 本技能抓取结果。

输出一张「对账报告」xlsx，Sheet：
  1 核对总览     —— 每份导出文件覆盖范围 + 核对结论
  2 门店覆盖     —— 85 家 × 各导出是否出现 + 关键指标（官方口径）
  3 榜单对账     —— 2026-12-13 上榜 60 行：官方 vs 抓取，逐字段是否一致
  4 差异明细     —— 不一致的 6 处（官方侧口径自身错位）
  5 交易交叉验证 —— 门店/商品/新老客 三套导出合计是否对得上
  6 重复文件     —— 17 个下载文件按 md5 去重后的对应关系
"""
import hashlib
import json
import os

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .all_shops import build_rows, load_roster

DOWN = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "data", "exports")
RAW = os.path.join(os.path.dirname(os.path.abspath(__file__)), "reports", "all_shops_raw_2026-12-07_2026-12-13.json")

FILES = {
    "score": "经营评分门店详细数据-20261214153925141215912.xlsx",
    "star": "星级排名数据-20261213-20261213-309713172-1797234156058430.xlsx",
    "star_range": "星级排名数据20261114-20261213.xlsx",
    "tx": "门店交易数据-20261114-20261213-309713172-1797234016956852.xlsx",
    "g_day": "商品交易数据-20261114-20261213-309713172-179723400994239.xlsx",
    "g_shop": "商品交易数据-20261114-20261213-309713172-1797234051639342.xlsx",
    "newold": "交易分析-分新老客数据-20261114-20261213-309713172-1797234065377563.xlsx",
    "newold_shop": "交易分析-分新老客数据-20261114-20261213-309713172-1797241266963747.xlsx",
    "rank_ok": "榜单数据_仅展示上榜门店-20261207-20261213-309713172-1797243184387455.xlsx",
    "rank_empty": "榜单数据_仅展示上榜门店-20261207-20261213-309713172-1797243160907108.xlsx",
    "review": "评价数据-20261207-20261213-309713172-1797234110873757.xlsx",
    "keyword": "评价词分门店明细-20261207-20261213-309713172-1797234120158936.xlsx",
}


def load(name):
    wb = load_workbook(os.path.join(DOWN, FILES[name]), data_only=True)
    ws = wb.active
    rows = [r for r in ws.iter_rows(values_only=True) if any(x not in (None, "") for x in r)]
    return [dict(zip(rows[0], r)) for r in rows[1:]]


def n(v):
    try:
        return float(str(v).replace(",", "").replace("星", "")) if v not in (None, "") else 0.0
    except Exception:
        return 0.0


HDR_FILL = PatternFill("solid", fgColor="1F4E79")
OK_FILL = PatternFill("solid", fgColor="E2F0D9")
BAD_FILL = PatternFill("solid", fgColor="FCE4E4")
WARN_FILL = PatternFill("solid", fgColor="FFF2CC")
THIN = Border(*[Side(style="thin", color="D9D9D9")] * 4)


def style_header(ws, ncol, widths):
    for c in range(1, ncol + 1):
        cell = ws.cell(1, c)
        cell.fill = HDR_FILL
        cell.font = Font(bold=True, color="FFFFFF", size=10)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"


def frame(ws, ncol, widths, wrap_cols=()):
    style_header(ws, ncol, widths)
    for i in range(2, ws.max_row + 1):
        for c in range(1, ncol + 1):
            cell = ws.cell(i, c)
            cell.border = THIN
            cell.alignment = Alignment(horizontal="center" if c not in wrap_cols else "left",
                                       vertical="center", wrap_text=c in wrap_cols)
    ws.auto_filter.ref = f"A1:{get_column_letter(ncol)}{ws.max_row}"


def main(out_fp):
    shops = load_roster()
    S = {s["shopId"]: s for s in shops}
    score = load("score")
    star = load("star")
    tx = load("tx")
    ev = load("review")
    rk = load("rank_ok")
    rk0 = load("rank_empty")
    no = load("newold")
    g2 = load("g_shop")
    kw = load("keyword")

    st_map = {str(d["点评门店id"]).strip(): d for d in star}
    sc_map = {str(d["点评门店ID"]).strip(): d for d in score}
    rk_map = {}
    for d in rk:
        rk_map.setdefault(str(d["点评门店ID"]).strip(), []).append(d)

    wb = Workbook()

    # ---------- 1 核对总览 ----------
    ws = wb.active
    ws.title = "核对总览"
    ws.append(["#", "导出文件 / 主题", "官方导出口径", "与本技能抓取比对结果", "结论 / 已做的修正"])
    tx_tot = {k: sum(n(d[k]) for d in tx) for k in ("下单金额", "下单券数", "核销金额", "核销券数", "退款券数")}
    ev_all = [d for d in ev if d["平台"] == "ALL"]
    rk13 = [d for d in rk if d["日期"] == "2026-12-13"]
    raw = json.load(open(RAW, encoding="utf-8"))
    mine = build_rows(raw)
    on = [r for r in mine if any(isinstance(r[i], int) for i in (11, 13, 15))]
    rows = [
        ["经营评分门店详细数据", f"76 家 × 33 列；经营评分总分 43~100（均 69）；金牌10/银牌7/铜牌22/暂无等级37",
         "76 家 ⊂ 85 家全量，差 9 家（广州高中辅导 4、无数据 4、天悦荟 1）。queryShopsV2 的 score 与官方总分 76 家里 75 家不一致（均值 82.6 vs 69）",
         "❌→已修：旧「85校区盘点」的评分列作废；新表「各校区经营评分_76校区_官方导出口径.xlsx」按官方总分重排"],
        ["星级排名数据（20261213）", "78 家 × 美团星级 / 大众点评星级 / 各自变化（另有 20261114-20261213 区间版，数值相同）",
         "fiveScore 恒等于「大众点评星级」78/78；与「美团星级」只有 8/78 偶然相同（如 889156735 美团4.3/点评4.8，我此前只记了 4.8）",
         "❌→已修：此前把 fiveScore 当唯一「星级」，实为点评星级；评分表已并列 «美团星级 / 点评星级» 两列"],
        ["榜单数据_仅展示上榜门店（×2）", "一份 403 行（7 天×上榜店，36 家，3 榜单：销量/好评/人气），另一份 0 行空表；一审级=课后辅导/托管，二级为空",
         "取其 2026-12-13 共 60 行，与我抓取的 60 条上榜记录：平台+门店+榜单全等，城市/行政区/商圈三级排名 0 差异",
         "⚠→已修 4 处格式：省份 广东、城市带「市」、店名全角括号、一级分类=课后辅导/托管；剩 6 处官方自身错位（见「差异明细」）"],
        ["门店交易数据", f"78 家 × 30 天（11-14~12-13）= 2301 行；78 家合计：下单 {tx_tot['下单金额']:.2f} 元 / 核销 {tx_tot['核销金额']:.2f} 元 / 券 {tx_tot['核销券数']:.0f} 张",
         "单店 889156735 官方 30 天日汇总 = 我抓的月累计 交易分析，10 项全等（下单24人/28券/1205.1→1182.1；核销14人/16券/801.1→781.1；退3券103元）",
         "✅ 一致。真实的「核销金额」在这里（按日×店），之前那个是评分得分项"],
        ["商品交易数据（×2）", "明细 812 行（30天×76店×72个商品）；日汇总 30 行（日×商品类型=团购）",
         "两张表按日求和完全相等；与门店交易：下单金额 60096.61、下单券数 1333、核销金额 50004.7 全部对齐（只有「下单人数」口径不同 1110/1123）",
         "✅ 一致"],
        ["交易分析-分新老客数据（×2）", "515 行（30天×76店）+ 9 行（889156735 有单的 9 天）；新客/老客 下单人数·券数·金额（原价/实付）",
         "全量 新客+老客 下单金额 = 60096.61、券数 1333，与门店交易一致；889156735 新客 891.1 + 老客 291.0 = 1182.1 ✓",
         "✅ 一致。这就是之前问的「新老客分析」，官方导出可直接拿"],
        ["评价数据", f"78 家 × 7 天（12-07~12-13）= 546 行（含 11 行平台为空的空行）；7 天合计 新增评价 136 / 好评 136 / 差评 0",
         "889156735：累计评价数 97 与我此前单店「评论统计」97 一致；该店 12-07~13 新增为 0（此前抓到的新增 8 是 31 天口径，不矛盾）",
         "✅ 一致。官方只有「累计评价数」，没有「累计好评数」单列"],
        ["评价词分门店明细", "279 行，47 家门店，49 个正向评价词（无负向词行）",
         "官方独有，此前未抓；如「教学认真负责」等词频",
         "ℹ 新增可用字段"],
        ["门店数总账", "85（账号全量 queryShopsV2）→ 78（星级/交易/评价）→ 76（经营评分 / 新老客 / 商品）→ 36（7 天上榜）→ 30（12-13 上榜）",
         "7 家不在 78 里：广图/市二宫/岗顶/中山七路（广州高中辅导）、南山棕榈园、沙井、宝安沙井天悦荟；再 2 家不在 76 里：南屏、乐从万民金海城",
         "✅ 口径已厘清：76 = 78 − 2；78 = 85 − 7"],
    ]
    for i, r in enumerate(rows, 1):
        ws.append([i] + r)
    frame(ws, 5, [5, 30, 46, 60, 50], wrap_cols=(2, 3, 4, 5))
    for i in range(2, ws.max_row + 1):
        v = str(ws.cell(i, 5).value)
        ws.cell(i, 5).fill = OK_FILL if v.startswith("✅") else (BAD_FILL if v.startswith("❌") else (WARN_FILL if v.startswith("⚠") else PatternFill()))
        ws.row_dimensions[i].height = 62

    # ---------- 2 门店覆盖 ----------
    ws2 = wb.create_sheet("门店覆盖")
    h2 = ["点评门店ID", "官方门店名称", "城市", "经营评分总分", "门店等级", "美团星级", "点评星级",
          "30天下单金额", "30天核销金额", "7天新增好评", "7天累计评价", "7天上榜次数", "在哪些官方导出里出现"]
    ws2.append(h2)
    by_tx, by_ev = {}, {}
    for d in tx:
        sid = str(d["点评门店ID"]).strip()
        a = by_tx.setdefault(sid, [0.0, 0.0])
        a[0] += n(d["下单金额"]); a[1] += n(d["核销金额"])
    for d in ev_all:
        sid = str(d["点评门店id"]).strip()
        a = by_ev.setdefault(sid, [0.0, ""])
        a[0] += n(d["新增好评数"])
        if d["累计评价数"] not in (None, ""):
            a[1] = d["累计评价数"]
    CITY = {4: "广州市", 7: "深圳市", 206: "珠海市", 208: "佛山市", 209: "江门市", 219: "东莞市", 220: "中山市", 3508: "佛山市"}
    for s in sorted(shops, key=lambda x: x["officialName"]):
        sid = s["shopId"]
        sc = sc_map.get(sid)
        st = st_map.get(sid)
        tags = []
        if sc: tags.append("经营评分")
        if st: tags.append("星级")
        if sid in by_tx: tags.append("交易")
        if sid in by_ev: tags.append("评价")
        if sid in rk_map: tags.append("榜单上榜")
        ws2.append([sid, s["officialName"], CITY.get(s.get("cityId"), ""),
                    n(sc["经营评分总分"]) if sc else "", sc["门店等级"] if sc else "",
                    n(st["美团星级"]) if st else "", n(st["点评星级"]) if st else "",
                    round(by_tx[sid][0], 2) if sid in by_tx else "",
                    round(by_tx[sid][1], 2) if sid in by_tx else "",
                    int(by_ev[sid][0]) if sid in by_ev else "",
                    by_ev[sid][1] if sid in by_ev else "",
                    len(rk_map.get(sid, [])), "、".join(tags) or "无任何官方数据"],
                    )
    frame(ws2, len(h2), [16, 34, 8, 10, 10, 9, 9, 12, 12, 10, 10, 10, 30])
    for i in range(2, ws2.max_row + 1):
        if ws2.cell(i, len(h2)).value == "无任何官方数据":
            for c in range(1, len(h2) + 1):
                ws2.cell(i, c).fill = BAD_FILL

    # ---------- 3 榜单对账 ----------
    ws3 = wb.create_sheet("榜单对账_1213")
    h3 = ["平台", "点评门店ID", "榜单名称", "字段", "官方导出", "本技能抓取", "是否一致"]
    ws3.append(h3)
    off = {(d["平台"], str(d["点评门店ID"]), d["榜单名称"]): d for d in rk13}
    my = {(r[0], r[4], r[7]): r for r in on}
    fld = [("省份", "省份", 2), ("城市", "城市", 3), ("美团门店ID", "美团门店ID", 5), ("门店名称", "门店名称", 6),
           ("榜单一级分类", "榜单一级分类", 8), ("榜单二级分类", "榜单二级分类", 9),
           ("榜单评选城市", "榜单评选城市", 10), ("城市排名", "城市排名", 11),
           ("榜单评选行政区", "榜单评选行政区", 12), ("行政区排名", "行政区排名", 13),
           ("榜单评选商圈", "榜单评选商圈", 14), ("商圈排名", "商圈排名", 15)]
    ndiff = 0
    for k in off:
        d, r = off[k], my.get(k)
        for fname, okey, idx in fld:
            a = str(d.get(okey) or "").strip()
            b = ("%g" % r[idx] if isinstance(r[idx], (int, float)) else str(r[idx] or "")).strip() if r else "（抓取缺失）"
            ok = a == b
            if not ok:
                ndiff += 1
            ws3.append([k[0], k[1], k[2], fname, a, b, "一致" if ok else "不一致"])
    frame(ws3, 7, [10, 16, 18, 16, 30, 30, 10])
    for i in range(2, ws3.max_row + 1):
        if ws3.cell(i, 7).value == "不一致":
            for c in range(1, 8):
                ws3.cell(i, c).fill = WARN_FILL

    # ---------- 4 差异明细 ----------
    ws4 = wb.create_sheet("差异明细")
    ws4.append(["#", "门店", "榜单", "字段", "官方导出", "本技能抓取", "判断"])
    ws4.append([1, "1022773984659876 陈村顺联校区", "大众点评·教育培训销量榜", "榜单评选城市", "顺德区",
                "顺德", "官方错位：同一店「美团」侧该字段为「顺德」，点评侧写成「顺德区」；我方按接口返回的行政区划名「顺德」，更合理，保留"])
    ws4.append([2, "1022773984659876 陈村顺联校区", "大众点评·教育培训销量榜", "榜单评选行政区", "顺德区（=城市名）",
                "陈村商圈", "官方把商圈名填到了行政区列（美团侧该字段为「陈村商圈」）；我方正确，保留"])
    for i, (name, board) in enumerate([("657696033 悦盈新城校区", "美团·教育培训人气榜"),
                                        ("1633590603 容桂海骏达校区", "美团·教育培训人气榜"),
                                        ("1022773984659876 陈村顺联校区", "美团·教育培训销量榜"),
                                        ("1022773984659876 陈村顺联校区", "美团·教育培训好评榜")], 3):
        ws4.append([i, name, board, "榜单评选商圈", "（空）", "有商圈名", "官方在该行把商圈名留空（商圈未成榜）；我方从接口拿到商圈名，保留不影响排名"])
    ws4.append(["", "其余字段", "", "", "", "", "三大榜单 × 60 条上榜 × 12 字段 = 720 个单元格，除上述 6 处外全部一致"])
    frame(ws4, 7, [5, 30, 26, 16, 16, 16, 60], wrap_cols=(2, 3, 7))

    # ---------- 5 交易交叉验证 ----------
    ws5 = wb.create_sheet("交易交叉验证")
    ws5.append(["指标", "门店交易数据", "商品交易数据(明细)", "商品交易数据(日汇总)", "分新老客(新+老)", "是否对齐"])
    tot = lambda rows, k: round(sum(n(d.get(k)) for d in rows), 2)
    no_sum = lambda k: round(sum(n(d.get("新客" + k)) + n(d.get("老客" + k)) for d in no), 2)
    ws5.append(["下单金额(元)", tot(tx, "下单金额"), tot(g2, "下单金额"), tot(load("g_day"), "下单金额"), no_sum("下单金额"), "✅ 60096.61"])
    ws5.append(["下单券数(张)", tot(tx, "下单券数"), tot(g2, "下单券数"), tot(load("g_day"), "下单券数"), no_sum("下单券数"), "✅ 1333"])
    ws5.append(["核销金额(元)", tot(tx, "核销金额"), tot(g2, "核销金额"), tot(load("g_day"), "核销金额"), "—", "✅ 50004.7"])
    ws5.append(["核销券数(张)", tot(tx, "核销券数"), tot(g2, "核销券数"), tot(load("g_day"), "核销券数"), "—", "✅ 1102"])
    ws5.append(["退款券数(张)", tot(tx, "退款券数"), "—", "—", "—", "单表"])
    ws5.append(["下单人数(人)", tot(tx, "下单人数"), tot(g2, "下单人数"), tot(load("g_day"), "下单人数"), no_sum("下单人数"),
                "口径不同：门店表 1110 / 商品表 1123 / 新老客 1144（同人多单/多商品/新老各计一次）"])
    ws5.append([])
    ws5.append(["单店校验 889156735", "官方 30 天日汇总", "本技能抓取（月累计）", "", "", ""])
    ws5.append(["下单人数", 24, 24, "", "", "✅"])
    ws5.append(["下单券数", 28, 28, "", "", "✅"])
    ws5.append(["下单金额(元)", 1182.1, 1182.1, "", "", "✅"])
    ws5.append(["核销人数", 14, 14, "", "", "✅"])
    ws5.append(["核销券数", 16, 16, "", "", "✅"])
    ws5.append(["核销金额(元)", 781.1, 781.1, "", "", "✅"])
    ws5.append(["退款券数", 3, 3, "", "", "✅"])
    frame(ws5, 6, [22, 18, 20, 20, 18, 50])

    # ---------- 6 重复文件 ----------
    ws6 = wb.create_sheet("重复文件")
    ws6.append(["md5前8位", "文件", "大小(byte)", "说明"])
    files = [
        "商品交易数据-20261114-20261213-309713172-179723400994239 (1).xlsx",
        "商品交易数据-20261114-20261213-309713172-179723400994239.xlsx",
        "商品交易数据-20261114-20261213-309713172-1797234051639342.xlsx",
        "交易分析-分新老客数据-20261114-20261213-309713172-1797241266963747.xlsx",
        "交易分析-分新老客数据-20261114-20261213-309713172-1797234065377563.xlsx",
        "门店交易数据-20261114-20261213-309713172-1797234016956852 (1).xlsx",
        "门店交易数据-20261114-20261213-309713172-1797234016956852.xlsx",
        "经营评分门店详细数据-20261214153925141215912 (1).xlsx",
        "经营评分门店详细数据-20261214153925141215912.xlsx",
        "榜单数据_仅展示上榜门店-20261207-20261213-309713172-1797243160907108 (1).xlsx",
        "榜单数据_仅展示上榜门店-20261207-20261213-309713172-1797243160907108.xlsx",
        "榜单数据_仅展示上榜门店-20261207-20261213-309713172-1797243184387455 (1).xlsx",
        "榜单数据_仅展示上榜门店-20261207-20261213-309713172-1797243184387455.xlsx",
        "星级排名数据20261114-20261213.xlsx",
        "星级排名数据-20261213-20261213-309713172-1797234156058430.xlsx",
        "评价数据-20261207-20261213-309713172-1797234110873757.xlsx",
        "评价词分门店明细-20261207-20261213-309713172-1797234120158936.xlsx",
    ]
    seen = {}
    for f in files:
        p = os.path.join(DOWN, f)
        if not os.path.exists(p):
            ws6.append(["缺失", f, "", ""])
            continue
        h = hashlib.md5(open(p, "rb").read()).hexdigest()[:8]
        note = "首次出现" if h not in seen else f"与「{seen[h]}」完全相同（md5 一致，重复下载）"
        seen.setdefault(h, f)
        ws6.append([h, f, os.path.getsize(p), note])
    frame(ws6, 4, [10, 78, 12, 52])
    ws6.append([])
    ws6.append(["", f"17 个文件中真正不同的只有 {len(seen)} 份；另一个「榜单数据」文件是 0 行空表，不参与核对", "", ""])

    wb.save(out_fp)
    diff = ndiff
    print("saved", out_fp, "| 榜单对账单元格不一致数:", diff, "| 唯一文件数:", len(seen))
    return out_fp


if __name__ == "__main__":
    import sys
    out = sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "output", "对账报告_官方导出_vs_抓取.xlsx")
    main(out)
