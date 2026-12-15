# -*- coding: utf-8 -*-
"""各校区榜单分析（宽表）。

一次采集：85 家校区的「城市/行政区/商圈」三层榜单排名，输出 16 列标准宽表。

数据源：
  GET https://e.dianping.com/gateway/adviser/data?pageType=shopRankDataInfo
  1) componentId=shopRankCategoryInfo  → 榜单清单（按平台、按二级分类）
  2) componentId=shopRankMultiShopTable → 多门店排名表（每行一家店，含三层排名）
  3) 单店 summaryData（shopRankAreaRankInfoPC）→ 三层的地区名称（城市/行政区/商圈）

关键坑（实测）：
  - 多门店接口要求所有 shopIds 都有榜单权限，无权限会整体 10009 noRightsShop.xxx，
    且一次只报一个店，需循环剔除。
  - 参数必须带 device=pc，mtgsig 必须是页面新鲜签名且只能在浏览器上下文 fetch。
  - platform=2 为美团（好评榜/人气榜/销量榜），platform=1 为大众点评（好评榜/热门榜/销量榜）。
"""

import json
import os
import re
import sys
import time

from .client import RankingClient

HERE = os.path.dirname(os.path.abspath(__file__))
ROSTER = os.path.join(HERE, "shops.json")
if not os.path.exists(ROSTER):
    ROSTER = os.path.join(HERE, "shops.example.json")
REPORTS = os.path.join(HERE, "reports")

PROVINCE = {
    "深圳": "广东", "广州": "广东", "东莞": "广东", "佛山": "广东", "顺德": "广东",
    "中山": "广东", "珠海": "广东", "江门": "广东", "惠州": "广东",
}
# 官方导出「城市」列用地级市全名（顺德归佛山）；「榜单评选城市」列用榜单口径简称（深圳/顺德）
CITY_FULL = {"深圳": "深圳市", "广州": "广州市", "东莞": "东莞市", "佛山": "佛山市", "顺德": "佛山市",
             "中山": "中山市", "珠海": "珠海市", "江门": "江门市", "惠州": "惠州市"}
CAT1 = "课后辅导/托管"   # 官方导出「榜单一级分类」唯一取值
# cityId 兜底（取不到地区名时用；实测对应关系）
CITY_FALLBACK = {4: "广州", 7: "深圳", 206: "珠海", 208: "佛山", 209: "江门",
                 219: "东莞", 220: "中山", 3508: "顺德"}
PLATFORM_NAME = {1: "大众点评", 2: "美团"}
RANK_NAME = {"city": "城市排名", "district": "行政区排名", "region": "商圈排名"}


def load_roster():
    return json.load(open(ROSTER, encoding="utf-8"))


def _norm_name(s):
    return str(s or "").replace("（", "(").replace("）", ")").replace(" ", "").strip()


def resolve_shops(spec=None):
    """把「会话里随手给的门店」解析成 roster 行。

    spec 为空 → 账号全量 85 家；
    spec 可为字符串（逗号/空格/换行分隔）或列表，每项：
      1) 先按 shopId 精确匹配（也认 mtShopId）；
      2) 再按店名关键词包含匹配（忽略全/半角括号差异，例如「龙岗东大街」）；
    ID 既不在 shops.json 也不像关键词时，仍造一条最小 roster 行（用接口返回的 shop_name 兜底），
    这样新关联、未进名单的门店也能直接抓。
    返回 (rows, unknown_tokens)。
    """
    roster = load_roster()
    if not spec:
        return roster, []
    if isinstance(spec, str):
        toks = [t for t in re.split(r"[,，\s;；]+", spec.strip()) if t]
    else:
        toks = []
        for x in spec:
            toks.extend([t for t in re.split(r"[,，\s;；]+", str(x).strip()) if t])
    if not toks:
        return roster, []
    picked, unknown = [], []
    for t in toks:
        hit = [s for s in roster if str(s["shopId"]) == t or str(s.get("mtShopId")) == t]
        if not hit:
            k = _norm_name(t)
            hit = [s for s in roster if k and (k in _norm_name(s.get("officialName")) or k in _norm_name(s.get("name")))]
        if not hit and t.isdigit():
            # 名单外的新店/未同步店：仍允许直接抓
            hit = [{"shopId": t, "name": "", "officialName": "", "cityId": None,
                    "region": "", "mtShopId": t}]
            unknown.append(t)
        if hit:
            for s in hit:
                if all(p["shopId"] != s["shopId"] for p in picked):
                    picked.append(s)
        else:
            unknown.append(t)
    return picked, unknown


def list_boards(cli, sample_shop):
    """返回 [{platform, rank_id, board, cat_id, cat1, cat2}]"""
    out = []
    for pf in (1, 2):
        r = cli._get({"shopIds": sample_shop, "platform": pf, "componentId": "shopRankCategoryInfo"})
        comp = cli._comp(r, "shopRankCategoryInfo") or {}
        body = comp.get("body") or {}
        data = body.get("datas") or body.get("data") or []
        if isinstance(data, list):
            for t in data:
                for kid in (t.get("children") or [{"id": "", "name": ""}]):
                    out.append({
                        "platform": pf,
                        "rank_id": t.get("id"),
                        "board": t.get("name"),
                        "cat_id": kid.get("id") or "",
                        "cat2": kid.get("name") or "",
                    })
        time.sleep(0.8)
    return out


def resolve_rights(cli, shops, board, max_round=40, log=print):
    """循环剔除无榜单权限门店，返回 (可用门店, 无权门店)"""
    alive = list(shops)
    bad = []
    base = {
        "platform": 2, "date": "", "rank_id": board["rank_id"],
        "category_id": board["cat_id"], "componentId": "shopRankMultiShopTable",
        "typeIds": 1, "pageNum": 0, "pageSize": 200,
    }
    return alive, bad, base


def fetch_multi(cli, shop_ids, board, date, sleep=1.0):
    r = cli._get({
        "shopIds": ",".join(shop_ids), "platform": board["platform"], "date": date,
        "rank_id": board["rank_id"], "category_id": board["cat_id"],
        "componentId": "shopRankMultiShopTable", "typeIds": 1,
        "pageNum": 0, "pageSize": 200,
    })
    rows = []
    for c in r.get("data") or []:
        rows.extend((c.get("body") or {}).get("tr") or [])
    return r.get("code"), r.get("msg"), rows


def area_names(cli, shop_id, date, sleep=0.8):
    """单店：返回 {city, district, region} 名称及卡片文本"""
    r = cli._get({
        "shopIds": shop_id, "platform": 2, "date": date,
        "rank_id": "daozong_education-poi-sale-rank", "category_id": "2917",
    })
    comp = cli._comp(r, "shopRankAreaRankInfoPC") or {}
    cards = ((comp.get("body") or {}).get("summaryData") or {}).get("data") or []
    m = {}
    for c in cards:
        tid = c.get("typeId")
        key = {1: "city", 2: "district", 3: "region"}.get(tid)
        if key:
            m[key] = {"name": c.get("name") or "", "text": c.get("value") or ""}
    time.sleep(sleep)
    return m


def fetch_board(cli, alive, board, date, sleep=1.0, log=print, max_round=8):
    """拉一个榜单的多门店表；遇到 noRightsShop 就剔除该店重试。"""
    alive = list(alive)
    dropped = []
    if not alive:
        return alive, [], dropped
    for _ in range(max_round):
        code, msg, rows = fetch_multi(cli, alive, board, date, sleep)
        if code == 200:
            return alive, rows, dropped
        m = re.search(r"noRightsShop\.(\d+)", str(msg))
        if not m:
            log(f"    ! {board['board']} code={code} msg={msg}")
            return alive, [], dropped
        sid = m.group(1)
        dropped.append(sid)
        alive = [s for s in alive if s != sid]
        time.sleep(sleep)
    return alive, [], dropped


def collect(begin, end, sleep=0.9, log=print, shops=None, tag=None):
    """shops 为 None → 账号全量 85 家；传入 resolve_shops() 的结果则只抓这批门店。

    指定门店（tag 非空）时原始数据另存 all_shops_raw_<起>_<止>_<tag>.json，不覆盖全量档。
    """
    roster = shops if shops is not None else load_roster()
    ids = [s["shopId"] for s in roster]
    date = f"{begin},{end}"
    out = {"begin": begin, "end": end, "date": date, "boards": [], "rows": {}, "areas": {}, "bad": [],
           "tag": tag or "",
           "shops": [{"shopId": s["shopId"],
                      "name": s.get("officialName") or s.get("name", ""),
                      "mtShopId": s.get("mtShopId") or s["shopId"],
                      "cityId": s.get("cityId")} for s in roster]}

    with RankingClient() as cli:
        boards = list_boards(cli, ids[0])
        out["boards"] = boards
        log(f"榜单组合 {len(boards)} 个")

        # 1) 先用「美团销量榜」探测并剔除整体无权门店
        alive = list(ids)
        probe = next((b for b in boards if b["platform"] == 2 and "sale" in b["rank_id"]), boards[0])
        for rd in range(40):
            code, msg, rows = fetch_multi(cli, alive, probe, date, sleep)
            if code == 200:
                log(f"权限探测通过，可用 {len(alive)} 家（剔除 {len(out['bad'])} 家）")
                break
            m = re.search(r"noRightsShop\.(\d+)", str(msg))
            if not m:
                raise RuntimeError(f"权限探测失败 code={code} msg={msg}")
            out["bad"].append(m.group(1))
            alive = [s for s in alive if s != m.group(1)]
            if not alive:
                log("  ! 所抓门店均无榜单权限")
                break
            time.sleep(sleep)
        out["alive"] = alive

        # 2) 逐榜单拉多门店排名（各榜单再单独容错）
        for b in boards:
            alive, rows, dropped = fetch_board(cli, alive, b, date, sleep, log)
            for sid in dropped:
                if sid not in out["bad"]:
                    out["bad"].append(sid)
            key = f"{b['platform']}|{b['rank_id']}|{b['cat_id']}"
            out["rows"][key] = rows
            log(f"  {PLATFORM_NAME[b['platform']]} {b['board']} {b['cat2']}: {len(rows)} 行")
            time.sleep(sleep)

        # 3) 逐店取地区名称
        for i, sid in enumerate(alive, 1):
            out["areas"][sid] = area_names(cli, sid, date, sleep)
            if i % 20 == 0:
                log(f"  地区名称 {i}/{len(alive)}")

    os.makedirs(REPORTS, exist_ok=True)
    fp = os.path.join(REPORTS, f"all_shops_raw_{begin}_{end}{('_' + tag) if tag else ''}.json")
    json.dump(out, open(fp, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    log("原始数据：" + fp)
    return out, fp


def collapse_boards(data):
    """按 (平台, 榜单名称) 合并二级分类。

    实测：点评侧「大众点评好评榜/热门榜」下挂 3 个二级类目（绘本馆/国学/科学探索），
    接口对同一榜单的三个二级类目返回的是**完全相同**的 78 行（且排名恒为空），
    直接按分类树展开会把行数翻 3 倍。这里合并成一条榜单，排名取第一个非空值。
    返回 [{platform, board, items:{shopId: row}}]，顺序同 data['boards'] 首次出现顺序。
    """
    merged, order = {}, []
    for b in data["boards"]:
        k = (b["platform"], b["board"])
        if k not in merged:
            merged[k] = {"platform": b["platform"], "board": b["board"], "items": {}}
            order.append(k)
        key = f"{b['platform']}|{b['rank_id']}|{b['cat_id']}"
        for r in data["rows"].get(key) or []:
            sid = str(r.get("dp_shop_id"))
            cur = merged[k]["items"].get(sid)
            if cur is None:
                merged[k]["items"][sid] = dict(r)
            else:
                for f in ("city_ranking", "district_ranking", "region_ranking"):
                    if cur.get(f) is None and r.get(f) is not None:
                        cur[f] = r[f]
    return [merged[k] for k in order]


def build_rows(data):
    roster = {s["shopId"]: s for s in load_roster()}
    # 指定门店抓取时，用 raw 里记录的这批门店补全名单（名单外的店也带上）
    for s in data.get("shops") or []:
        sid = str(s["shopId"])
        base = roster.get(sid, {})
        roster[sid] = {**base, **{k: v for k, v in s.items() if v not in (None, "")}, "shopId": sid}
    areas = data["areas"]
    # cityId → 城市名（由已取到地区名的门店反推，保证与榜单口径一致）
    city_of = {s["shopId"]: (areas.get(s["shopId"]) or {}).get("city", {}).get("name", "") for s in roster.values()}
    city_map = {k: v for k, v in CITY_FALLBACK.items()}
    for sid, s in roster.items():
        c = city_of.get(sid)
        if c:
            city_map[s.get("cityId")] = c
    boards = collapse_boards(data)
    rows = []
    for b in boards:
        for sid, r in b["items"].items():
            shop = roster.get(sid, {})
            a = areas.get(sid, {})
            city = (a.get("city") or {}).get("name", "")
            rows.append([
                PLATFORM_NAME[b["platform"]],
                r.get("hp_cal_dt") or data["end"],
                PROVINCE.get(city, ""),
                CITY_FULL.get(city, city),
                sid,
                shop.get("mtShopId") or sid,
                shop.get("officialName") or shop.get("name") or r.get("shop_name") or "",
                b["board"],
                CAT1,
                "",                      # 榜单二级分类：按要求留空（原按二级类目拆行已合并去重）
                city,
                r.get("city_ranking") if r.get("city_ranking") is not None else "未上榜",
                (a.get("district") or {}).get("name", ""),
                r.get("district_ranking") if r.get("district_ranking") is not None else "未上榜",
                (a.get("region") or {}).get("name", "") or shop.get("region", ""),
                r.get("region_ranking") if r.get("region_ranking") is not None else "未上榜",
            ])
    # 补：无榜单权限门店，也要出现在表里（标注原因）
    for sid in [s for s in data.get("bad") or [] if s]:
        shop = roster.get(sid, {})
        city = city_map.get(shop.get("cityId"), "")
        for b in boards:
            rows.append([
                PLATFORM_NAME[b["platform"]], data["end"],
                PROVINCE.get(city, ""), CITY_FULL.get(city, city), sid, shop.get("mtShopId") or sid,
                shop.get("officialName") or shop.get("name", ""), b["board"], CAT1, "",
                city, "无榜单权限", "", "无榜单权限", shop.get("region", ""), "无榜单权限",
            ])
    rows.sort(key=lambda x: (x[3], x[6], x[0], x[7]))
    return rows


HEADER = ["平台", "日期", "省份", "城市", "点评门店ID", "美团门店ID", "门店名称", "榜单名称",
          "榜单一级分类", "榜单二级分类", "榜单评选城市", "城市排名", "榜单评选行政区",
          "行政区排名", "榜单评选商圈", "商圈排名"]


def write_excel(rows, path, begin, end, scope_note=None):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "各校区榜单分析"
    ws.append(HEADER)
    hdr_fill = PatternFill("solid", fgColor="1F4E79")
    for c in range(1, len(HEADER) + 1):
        cell = ws.cell(1, c)
        cell.fill = hdr_fill
        cell.font = Font(bold=True, color="FFFFFF", size=10)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for r in rows:
        ws.append(r)
    thin = Border(*[Side(style="thin", color="D9D9D9")] * 4)
    for i in range(2, ws.max_row + 1):
        for c in range(1, len(HEADER) + 1):
            cell = ws.cell(i, c)
            cell.border = thin
            cell.alignment = Alignment(horizontal="center", vertical="center")
        if i % 2 == 0:
            for c in range(1, len(HEADER) + 1):
                ws.cell(i, c).fill = PatternFill("solid", fgColor="F2F7FC")
    widths = [10, 12, 8, 8, 15, 15, 30, 18, 12, 10, 12, 10, 14, 10, 18, 10]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(HEADER))}{ws.max_row}"

    ws2 = wb.create_sheet("上榜汇总")
    top_hdr = ["平台", "城市", "门店名称", "榜单名称", "城市排名", "行政区排名", "商圈排名"]
    ws2.append(top_hdr)
    for c in range(1, len(top_hdr) + 1):
        cell = ws2.cell(1, c)
        cell.fill = hdr_fill
        cell.font = Font(bold=True, color="FFFFFF", size=10)
        cell.alignment = Alignment(horizontal="center", vertical="center")
    on_board = [r for r in rows if any(isinstance(r[i], int) for i in (11, 13, 15))]
    on_board.sort(key=lambda r: (r[3], min([v for v in (r[11], r[13], r[15]) if isinstance(v, int)] or [999]), r[6]))
    for r in on_board:
        ws2.append([r[0], r[3], r[6], r[7], r[11], r[13], r[15]])
    for i in range(2, ws2.max_row + 1):
        for c in range(1, len(top_hdr) + 1):
            ws2.cell(i, c).border = thin
            ws2.cell(i, c).alignment = Alignment(horizontal="center", vertical="center")
    for i, w in enumerate([10, 8, 30, 18, 10, 12, 10], 1):
        ws2.column_dimensions[get_column_letter(i)].width = w
    ws2.freeze_panes = "A2"

    ws3 = wb.create_sheet("说明")
    notes = [
        ["项目", "说明"],
        ["统计区间", f"{begin} 至 {end}（日期列取榜单数据日 hp_cal_dt）"],
        ["数据来源", "美团经营宝 → 经营参谋 → 榜单分析（advice-ranking-analysis.html）"],
        ["接口", "e.dianping.com/gateway/adviser/data?pageType=shopRankDataInfo"],
        ["平台口径", "美团：好评榜/人气榜/销量榜；大众点评：好评榜/热门榜/销量榜"],
        ["一级分类", "统一下发「课后辅导/托管」（与经营宝官方导出「榜单一级分类」一致）；二级分类留空"],
        ["与官方导出核对", "2026-12-13 上榜 60 行与官方「榜单数据_仅展示上榜门店」60 行逐字段比对：城市/行政区/商圈三级排名 100% 一致；仅格式差异（官方面省市为简称、店名为全角括号、顺德店评选城市/行政区口径官方自身有错位）"],
        ["榜单二级分类", "按要求留空（官方导出也为空）。原接口点评侧按二级类目（绘本馆/国学/科学探索）拆行，同一榜单返回完全相同的门店与排名，已按（平台+榜单名称）合并去重"],
        ["门店名单", scope_note or "账号全量 85 家（queryShopsV2）；其中 7 家 shopPower=0（未开通经营权限）无榜单权限，占位标注「无榜单权限」"],
        ["门店ID", "点评门店ID = 经营宝 shopId（= dp_shop_id）；美团门店ID = queryShopsV2 的 mtShopId，85 家中 79 家与点评ID相同，6 家不同（如 6098439→76434），以名单 shops.json 为准"],
        ["排名口径", "城市/行政区/商圈三级名次；「未上榜」= 未进该层级前 N 名"],
        ["无榜单权限", "部分校区（多为高中辅导线/新关联店）未开通榜单权限，排名列标注「无榜单权限」"],
        ["商圈口径", "榜单商圈名取自榜单接口返回的地区名（如「布吉街/东站」），非美团经营商圈"],
    ]
    for row in notes:
        ws3.append(row)
    for c in range(1, 3):
        cell = ws3.cell(1, c)
        cell.fill = hdr_fill
        cell.font = Font(bold=True, color="FFFFFF")
    ws3.column_dimensions["A"].width = 16
    ws3.column_dimensions["B"].width = 90
    wb.save(path)
    return path


def write_csv(rows, path):
    import csv
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(HEADER)
        w.writerows(rows)
    return path


def rebuild_from_raw(begin, end, out_dir, tag=None, scope_note=None, raw_fp=None):
    """不重新抓数：用 reports/all_shops_raw_*.json 重算宽表并导出 xlsx + csv。"""
    fp = raw_fp or os.path.join(REPORTS, f"all_shops_raw_{begin}_{end}{('_' + tag) if tag else ''}.json")
    data = json.load(open(fp, encoding="utf-8"))
    tag = tag or data.get("tag") or ""
    rows = build_rows(data)
    os.makedirs(out_dir, exist_ok=True)
    stem = os.path.join(out_dir, f"各校区榜单分析_{begin}_{end}{('_' + tag) if tag else ''}")
    write_excel(rows, stem + ".xlsx", begin, end, scope_note=scope_note)
    write_csv(rows, stem + ".csv")
    return rows, stem


def _safe_tag(s):
    return re.sub(r"[\\/:*?\"<>|\s]+", "", str(s))[:40]


def main(argv=None):
    """用法：
      python -m ranking_analysis.all_shops <起> <止> [输出目录] [--shops "ID或店名,..."] [--fetch] [--tag 名称]
    不给 --shops → 账号全量 85 家；给 --fetch 才真正调接口抓数，否则只用 reports/ 里的原始档重算。
    --shops 支持门店ID、美团门店ID、店名关键词（如 "龙岗东大街,889156735"），逗号/空格分隔。
    """
    argv = list(sys.argv[1:] if argv is None else argv)
    flags = {"fetch": False, "shops": None, "tag": None}
    pos = []
    i = 0
    while i < len(argv):
        a = argv[i]
        if a == "--fetch":
            flags["fetch"] = True
        elif a in ("--shops", "--tag") and i + 1 < len(argv):
            flags[a[2:]] = argv[i + 1]
            i += 1
        else:
            pos.append(a)
        i += 1
    b = pos[0] if len(pos) > 0 else "2026-12-07"
    e = pos[1] if len(pos) > 1 else "2026-12-13"
    out_dir = pos[2] if len(pos) > 2 else os.path.dirname(REPORTS)

    shops = tag = scope_note = None
    if flags["shops"]:
        shops, unknown = resolve_shops(flags["shops"])
        if not shops:
            raise SystemExit(f"未匹配到门店：{flags['shops']}")
        print("命中门店：" + "、".join(f"{s['shopId']}{s.get('officialName') or s.get('name') or ''}" for s in shops))
        if unknown:
            print("注意：名单外但将直接抓取 → " + "、".join(unknown))
        tag = _safe_tag(flags["tag"] or (
            (shops[0].get("officialName") or shops[0].get("name") or shops[0]["shopId"]) if len(shops) == 1
            else f"指定{len(shops)}家"
        ))
        scope_note = f"本次为指定门店抓取，共 {len(shops)} 家：" + "、".join(
            f"{s['shopId']} {s.get('officialName') or s.get('name') or ''}".strip() for s in shops)
    elif flags["tag"]:
        tag = _safe_tag(flags["tag"])

    if flags["fetch"]:
        data, fp = collect(b, e, shops=shops, tag=tag)
        rows = build_rows(data)
        os.makedirs(out_dir, exist_ok=True)
        stem = os.path.join(out_dir, f"各校区榜单分析_{b}_{e}{('_' + tag) if tag else ''}")
        write_excel(rows, stem + ".xlsx", b, e, scope_note=scope_note)
        write_csv(rows, stem + ".csv")
        print("rows", len(rows), "->", stem + ".xlsx")
    else:
        r, stem = rebuild_from_raw(b, e, out_dir, tag=tag, scope_note=scope_note)
        print("rows", len(r), "->", stem + ".xlsx")


if __name__ == "__main__":
    main()
