# -*- coding: utf-8 -*-
"""把 30 天经营数据（经营评分 / 交易 / 新老客 / 星级 / 累计评价 / 榜单）汇总成看板用 JSON。"""
import json, os, glob, datetime
from collections import defaultdict, Counter
from openpyxl import load_workbook

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def _load_config():
    fp = os.environ.get("DASHBOARD_CONFIG") or os.path.join(ROOT, "config.json")
    if not os.path.exists(fp):
        raise SystemExit("缺少 config.json：请复制 config/config.example.json 为 config.json 并填写文件路径")
    cfg = json.load(open(fp, encoding="utf-8"))
    base = lambda x: x if os.path.isabs(x) else os.path.join(ROOT, x)
    return cfg, {k: base(v) for k, v in cfg["paths"].items()}


CFG, PATHS = _load_config()
BEGIN = CFG.get("begin", "2026-11-14")
END = CFG.get("end") or (datetime.date.fromisoformat(BEGIN) + datetime.timedelta(days=29)).isoformat()
OUT_DIR = os.path.join(ROOT, CFG.get("out_dir", "output"))
SCORE_FP = PATHS["score"]
RANK_FP = PATHS["rank_raw"]
TX_FP = PATHS["tx"]
NEWOLD_FP = PATHS["newold"]
STAR_FP = PATHS["star"]
REVIEW_FP = PATHS["review7"]
STAR_DAILY_FP = PATHS["star_daily"]
REVIEW_DAILY_FP = PATHS["review_daily"]


def num(v):
    if v in (None, "", "-", "未上榜"):
        return 0.0
    try:
        return float(str(v).replace(",", "").replace("星", "").replace("%", ""))
    except Exception:
        return 0.0


def read_rows(fp):
    wb = load_workbook(fp, data_only=True)
    ws = wb.worksheets[0]
    it = ws.iter_rows(values_only=True)
    hdr = [str(h).strip() if h is not None else "" for h in next(it)]
    rows = []
    for r in it:
        if not any(x not in (None, "") for x in r):
            continue
        rows.append(dict(zip(hdr, r)))
    return hdr, rows


def pick(d, *names):
    for n in names:
        if n in d and d[n] not in (None, ""):
            return d[n]
    return ""


def main():
    dates = [(datetime.date.fromisoformat(BEGIN) + datetime.timedelta(days=i)).isoformat() for i in range(30)]
    didx = {d: i for i, d in enumerate(dates)}

    # ---------- 1. 经营评分（76 家，名单基准） ----------
    _, srows = read_rows(SCORE_FP)
    score = {}
    for d in srows:
        sid = str(d["点评门店ID"]).strip()
        score[sid] = {
            "id": sid,
            "mt": str(d["美团门店ID"]).strip(),
            "name": str(d["门店名称"]).strip(),
            "city": str(d["门店城市"]).strip(),
            "grade": str(d["门店等级"]).strip() or "暂无等级",
            "score": num(d["经营评分总分"]),
            "sub": [num(d["基础信息"]), num(d["商品丰富度"]), num(d["服务质量"]), num(d["商家经营"]), num(d["附加分"])],
            "good": int(num(d["近30天内新增好评数"])),
            "bad": int(num(d["近30天内新增差评数"])),
            "im": num(d.get("近30天IM60秒回复率（含自动回复）")),
        }

    # ---------- 2. 星级（78 家，按 76 家取） ----------
    _, strows = read_rows(STAR_FP)
    star = {}
    for d in strows:
        sid = str(d["门店ID"]).strip()
        star[sid] = {"mt": num(d["美团星级"]), "dp": num(d["大众点评点评星级"])}

    # ---------- 3. 交易 30 天（店×日） ----------
    _, txrows = read_rows(TX_FP)
    tx_shop = defaultdict(lambda: {"orderAmt": 0.0, "redeemAmt": 0.0, "orderCop": 0.0, "redeemCop": 0.0,
                                   "orderUsr": 0.0, "redeemUsr": 0.0, "refundAmt": 0.0})
    tx_daily = {d: {"order": 0.0, "redeem": 0.0, "orderCop": 0.0, "redeemCop": 0.0} for d in dates}
    tx_shop_daily = defaultdict(lambda: {"o": [0.0] * 30, "r": [0.0] * 30})
    for d in txrows:
        sid = str(d["点评门店ID"]).strip()
        if sid not in score:
            continue
        day = str(d["日期"])[:10]
        a = num(d["下单金额"]); r = num(d["核销金额"])
        s = tx_shop[sid]
        s["orderAmt"] += a; s["redeemAmt"] += r
        s["orderCop"] += num(d["下单券数"]); s["redeemCop"] += num(d["核销券数"])
        s["orderUsr"] += num(d["下单人数"]); s["redeemUsr"] += num(d["核销人数"])
        s["refundAmt"] += num(d["退款金额（原价）"])
        if day in didx:
            tx_shop_daily[sid]["o"][didx[day]] += a
            tx_shop_daily[sid]["r"][didx[day]] += r
        if day in tx_daily:
            tx_daily[day]["order"] += a; tx_daily[day]["redeem"] += r
            tx_daily[day]["orderCop"] += num(d["下单券数"]); tx_daily[day]["redeemCop"] += num(d["核销券数"])

    # ---------- 4. 新老客 30 天 ----------
    _, norows = read_rows(NEWOLD_FP)
    no_shop = defaultdict(lambda: {"newAmt": 0.0, "oldAmt": 0.0, "newCop": 0.0, "oldCop": 0.0, "newUsr": 0.0, "oldUsr": 0.0})
    no_daily = {d: {"new": 0.0, "old": 0.0} for d in dates}
    for d in norows:
        sid = str(d["点评门店ID"]).strip(); day = str(d["日期"])[:10]
        s = no_shop[sid]
        s["newAmt"] += num(d["新客下单金额"]); s["oldAmt"] += num(d["老客下单金额"])
        s["newCop"] += num(d["新客下单券数"]); s["oldCop"] += num(d["老客下单券数"])
        s["newUsr"] += num(d["新客下单人数"]); s["oldUsr"] += num(d["老客下单人数"])
        if day in no_daily:
            no_daily[day]["new"] += num(d["新客下单金额"]); no_daily[day]["old"] += num(d["老客下单金额"])

    # ---------- 5. 累计评价数（评价导出取最新一天 ALL） ----------
    _, rvrows = read_rows(REVIEW_FP)
    cum = {}
    rev7 = defaultdict(lambda: {"good": 0.0, "bad": 0.0, "cnt": 0.0})
    for d in rvrows:
        if str(d.get("平台", "")).upper() != "ALL":
            continue
        sid = str(d["点评门店id"]).strip()
        c = num(d["累计评价数"])
        if c:
            cum[sid] = max(cum.get(sid, 0), int(c))
        rev7[sid]["good"] += num(d["新增好评数"]); rev7[sid]["bad"] += num(d["新增差评数"]); rev7[sid]["cnt"] += num(d["新增评价数"])

    # ---------- 5b. 星级逐日（30 天，按店） ----------
    star_daily = {}
    if os.path.exists(STAR_DAILY_FP):
        _, stdrows = read_rows(STAR_DAILY_FP)
        for d in stdrows:
            sid = str(d["点评门店id"]).strip()
            day = str(d["日期"])[:10]
            if day not in didx:
                continue
            arr = star_daily.setdefault(sid, {"mt": [0.0] * 30, "dp": [0.0] * 30})
            arr["mt"][didx[day]] = num(d.get("美团星级"))
            arr["dp"][didx[day]] = num(d.get("点评星级"))
    # 星级变化导出里可能有无评级店铺整天为 0：用期末快照兜底最后一天
    for sid, arr in star_daily.items():
        if sid in star:
            if arr["mt"][29] == 0 and star[sid]["mt"]:
                arr["mt"][29] = star[sid]["mt"]
            if arr["dp"][29] == 0 and star[sid]["dp"]:
                arr["dp"][29] = star[sid]["dp"]

    # ---------- 5c. 新增好评逐日（评价统计接口真实条数） ----------
    good_daily = {}
    if os.path.exists(REVIEW_DAILY_FP):
        rd = json.load(open(REVIEW_DAILY_FP, encoding="utf-8"))
        for sid, item in (rd.get("shops") or {}).items():
            vals = item.get("vals") or []
            if len(vals) == 30:
                good_daily[sid] = [int(x) for x in vals]

    # ---------- 6. 榜单 30 天逐日 ----------
    raw = json.load(open(RANK_FP, encoding="utf-8"))
    areas = raw.get("areas", {})
    PLAT = {"1": "大众点评", "2": "美团"}
    # 有效榜单（有上榜记录的）
    boards_meta = {}
    for d, dd in raw["days"].items():
        for k, v in dd.items():
            bk = (str(v["platform"]), v["board"])
            boards_meta[bk] = v.get("total", 0)
    # 固定顺序：点评销量、美团好评、美团人气、美团销量
    order = [("1", "教育培训销量榜"), ("2", "教育培训好评榜"), ("2", "教育培训人气榜"), ("2", "教育培训销量榜")]
    boards = []
    bmap = {}
    for i, (plat, bname) in enumerate(order):
        label = {"1": "销量榜", "2": {"教育培训好评榜": "好评榜", "教育培训人气榜": "人气榜", "教育培训销量榜": "销量榜"}[bname]}[plat] if plat == "1" else {"教育培训好评榜": "好评榜", "教育培训人气榜": "人气榜", "教育培训销量榜": "销量榜"}[bname]
        boards.append({"idx": i, "platform": PLAT[plat], "name": bname.replace("教育培训", ""),
                       "label": f"{PLAT[plat]}·{label}", "short": label})
        bmap[(plat, bname)] = i

    # 每店每榜：上榜日期、各维度排名
    shop_board = defaultdict(lambda: [dict(days=0, bestCity=None, bestDist=None, bestReg=None, bestAll=None,
                                           sumCity=0, nCity=0, sumDist=0, nDist=0, sumReg=0, nReg=0, top10=0, series=[])
                                      for _ in range(4)])
    day_board_shops = [[set() for _ in range(4)] for _ in range(30)]
    board_records = [0, 0, 0, 0]
    board_shops = [set() for _ in range(4)]
    for day in dates:
        dd = raw["days"].get(day, {})
        for k, v in dd.items():
            bi = bmap.get((str(v["platform"]), v["board"]))
            if bi is None:
                continue
            for r in v["rows"]:
                sid = str(r.get("dp_shop_id"))
                c = r.get("city_ranking"); di = r.get("district_ranking"); re_ = r.get("region_ranking")
                if c is None and di is None and re_ is None:
                    continue
                board_records[bi] += 1
                board_shops[bi].add(sid)
                day_board_shops[didx[day]][bi].add(sid)
                sb = shop_board[sid][bi]
                sb["days"] += 1
                vals = [x for x in (c, di, re_) if x is not None]
                best = min(vals)
                sb["bestAll"] = best if sb["bestAll"] is None else min(sb["bestAll"], best)
                if best <= 10:
                    sb["top10"] += 1
                if c is not None:
                    sb["bestCity"] = c if sb["bestCity"] is None else min(sb["bestCity"], c)
                    sb["sumCity"] += c; sb["nCity"] += 1
                if di is not None:
                    sb["bestDist"] = di if sb["bestDist"] is None else min(sb["bestDist"], di)
                    sb["sumDist"] += di; sb["nDist"] += 1
                if re_ is not None:
                    sb["bestReg"] = re_ if sb["bestReg"] is None else min(sb["bestReg"], re_)
                    sb["sumReg"] += re_; sb["nReg"] += 1
                sb["series"].append([didx[day], best, c])

    # ---------- 7. 组装门店 ----------
    shops = []
    for sid, s in score.items():
        t = tx_shop.get(sid, {})
        n = no_shop.get(sid, {})
        st = star.get(sid, {"mt": 0, "dp": 0})
        area = areas.get(sid, {})
        dist = (area.get("district") or {}).get("name", "")
        region = (area.get("region") or {}).get("name", "")
        if not region and (area.get("region") or {}).get("text"):
            region = ""
        rb = []
        tot_days = 0; best_all = None; top10 = 0
        for bi in range(4):
            x = shop_board.get(sid, [dict(days=0)] * 4)[bi]
            days = x["days"]
            tot_days += days; top10 += x.get("top10", 0)
            if x.get("bestAll"):
                best_all = x["bestAll"] if best_all is None else min(best_all, x["bestAll"])
            if days:
                rb.append({"b": bi, "d": days, "bc": x["bestCity"], "ac": round(x["sumCity"] / x["nCity"], 1) if x["nCity"] else None,
                           "bd": x["bestDist"], "ad": round(x["sumDist"] / x["nDist"], 1) if x["nDist"] else None,
                           "br": x["bestReg"], "ar": round(x["sumReg"] / x["nReg"], 1) if x["nReg"] else None,
                           "t10": x["top10"], "best": x["bestAll"], "s": x["series"]})
        gd = good_daily.get(sid, [0] * 30)
        sd = star_daily.get(sid, {"mt": [0.0] * 30, "dp": [0.0] * 30})
        shops.append({
            "id": sid, "mt": s["mt"], "name": s["name"], "city": s["city"], "dist": dist, "region": region,
            "grade": s["grade"], "score": s["score"], "sub": s["sub"],
            "good": sum(gd) if sid in good_daily else int(s["good"]),  # 真实条数（逐日汇总）；缺失时回退旧口径
            "goodScore": int(s["good"]),  # 经营评分导出里的评分项得分（封顶 15），非条数
            "gd": gd, "bad": s["bad"], "im": s["im"],
            "starMt": st["mt"], "starDp": st["dp"], "sm": sd["mt"], "sd": sd["dp"], "cum": cum.get(sid, 0),
            "rev7": [rev7.get(sid, {}).get("good", 0), rev7.get(sid, {}).get("bad", 0)],
            "orderAmt": round(t.get("orderAmt", 0), 2), "redeemAmt": round(t.get("redeemAmt", 0), 2),
            "orderCop": int(t.get("orderCop", 0)), "redeemCop": int(t.get("redeemCop", 0)),
            "orderUsr": int(t.get("orderUsr", 0)), "redeemUsr": int(t.get("redeemUsr", 0)),
            "refundAmt": round(t.get("refundAmt", 0), 2),
            "newAmt": round(n.get("newAmt", 0), 2), "oldAmt": round(n.get("oldAmt", 0), 2),
            "newCop": int(n.get("newCop", 0)), "oldCop": int(n.get("oldCop", 0)),
            "rankDays": tot_days, "bestRank": best_all, "top10": top10, "rb": rb,
            "od": [round(x, 2) for x in tx_shop_daily.get(sid, {}).get("o", [0.0] * 30)],
            "rd": [round(x, 2) for x in tx_shop_daily.get(sid, {}).get("r", [0.0] * 30)],
        })
    shops.sort(key=lambda x: (-x["score"], x["name"]))

    # ---------- 8. 聚合 ----------
    n = len(shops)
    grade_cnt = Counter(s["grade"] for s in shops)
    grade_order = ["金牌", "银牌", "铜牌", "暂无等级"]
    sub_avg = [round(sum(s["sub"][i] for s in shops) / n, 2) for i in range(5)]
    sub_max = [round(max(s["sub"][i] for s in shops), 1) for i in range(5)]
    days_on = [len(day_board_shops[i][b]) for i in range(30) for b in range(4)]
    daily_board = [[len(day_board_shops[i][b]) for b in range(4)] for i in range(30)]

    # 周划分：自然周（周一~周日），期初 11-14~11-15 为 2 天
    weeks = []
    wk_id = 1
    i = 0
    while i < 30:
        d = datetime.date.fromisoformat(dates[i])
        if i == 0:
            j = 1  # 11-14 周六, 11-15 周日
        else:
            # 到本周日为止
            offset = (6 - d.weekday())  # 周一=0 → 到周日剩 6 天
            j = min(29, i + offset)
        weeks.append({
            "idx": wk_id, "start": i, "end": j, "begin": dates[i], "endDate": dates[j],
            "days": j - i + 1,
            "label": f"{dates[i][5:]} ~ {dates[j][5:]}",
            "tag": "期初" if wk_id == 1 else ("近7天" if j == 29 else f"前{30 // 7 - (wk_id - 1)}周" if False else ""),
        })
        wk_id += 1
        i = j + 1
    for k, w in enumerate(weeks):
        if w["end"] == 29:
            w["tag"] = "近7天"
        elif w["days"] == 7:
            w["tag"] = f"前{len(weeks) - 1 - k}周" if k < len(weeks) - 2 else "前1周"

    data = {
        "period": [BEGIN, END],
        "dates": dates,
        "weeks": weeks,
        "boards": [{"label": b["label"], "platform": b["platform"], "name": b["name"]} for b in boards],
        "boardStats": [{"records": board_records[i], "shops": len(board_shops[i]),
                        "avgDays": round(sum(next((x["d"] for x in s["rb"] if x["b"] == i), 0) for s in shops) / max(1, len(board_shops[i])), 1),
                        "top10": sum(next((x["t10"] for x in s["rb"] if x["b"] == i), 0) for s in shops)}
                       for i in range(4)],
        "shopCount": n,
        "cities": sorted({s["city"] for s in shops}),
        "gradeOrder": grade_order,
        "gradeCount": [grade_cnt.get(g, 0) for g in grade_order],
        "subAvg": sub_avg,
        "subMax": sub_max,
        "subNames": ["基础信息", "商品丰富度", "服务质量", "商家经营", "附加分"],
        "kpi": {
            "scoreAvg": round(sum(s["score"] for s in shops) / n, 1),
            "good": sum(s["good"] for s in shops), "bad": sum(s["bad"] for s in shops),
            "redeemAmt": round(sum(s["redeemAmt"] for s in shops), 2),
            "orderAmt": round(sum(s["orderAmt"] for s in shops), 2),
            "redeemCop": sum(s["redeemCop"] for s in shops), "orderCop": sum(s["orderCop"] for s in shops),
            "starMt": round(sum(s["starMt"] for s in shops if s["starMt"]) / max(1, sum(1 for s in shops if s["starMt"])), 2),
            "starDp": round(sum(s["starDp"] for s in shops if s["starDp"]) / max(1, sum(1 for s in shops if s["starDp"])), 2),
            "rankShops": sum(1 for s in shops if s["rankDays"] > 0),
            "rankRecords": sum(board_records),
            "newAmt": round(sum(s["newAmt"] for s in shops), 2), "oldAmt": round(sum(s["oldAmt"] for s in shops), 2),
        },
        "daily": {
            "order": [round(tx_daily[d]["order"], 2) for d in dates],
            "redeem": [round(tx_daily[d]["redeem"], 2) for d in dates],
            "orderCop": [int(tx_daily[d]["orderCop"]) for d in dates],
            "redeemCop": [int(tx_daily[d]["redeemCop"]) for d in dates],
            "newAmt": [round(no_daily[d]["new"], 2) for d in dates],
            "oldAmt": [round(no_daily[d]["old"], 2) for d in dates],
            "board": daily_board,
        },
        "shops": shops,
    }
    os.makedirs(OUT_DIR, exist_ok=True)
    out = os.path.join(OUT_DIR, "dashboard_data.json")
    json.dump(data, open(out, "w", encoding="utf-8"), ensure_ascii=False, separators=(",", ":"))
    print("shops", n, "json bytes", os.path.getsize(out))
    print("kpi", data["kpi"])
    print("grade", dict(zip(grade_order, data["gradeCount"])))
    print("subAvg", sub_avg, "subMax", sub_max)
    print("boardStats", data["boardStats"])
    print("weeks", [(w["label"], w["days"], w["tag"]) for w in weeks])
    print("review daily covered", len(good_daily), "good sum", sum(s["good"] for s in shops),
          "old score-field sum", sum(s["goodScore"] for s in shops))
    print("star daily covered", len(star_daily),
          "last-day mt/dp match snapshot:",
          sum(1 for s in shops if s["sm"][29] == s["starMt"]), sum(1 for s in shops if s["sd"][29] == s["starDp"]))
    print("gd last7 vs rev7 good match:", sum(1 for s in shops if sum(s["gd"][23:]) == s["rev7"][0]), "/", len(shops))
    print("cities", data["cities"], Counter(s["city"] for s in shops))
    print("missing star", sum(1 for s in shops if not s["starMt"]), "missing cum", sum(1 for s in shops if not s["cum"]))
    print("missing dist", sum(1 for s in shops if not s["dist"]), "missing region", sum(1 for s in shops if not s["region"]))
    print("daily order sum", sum(data["daily"]["order"]), "redeem", sum(data["daily"]["redeem"]))
    print("top5 redeem", [(s["name"], s["redeemAmt"]) for s in sorted(shops, key=lambda x: -x["redeemAmt"])[:5]])
    print("top5 rankdays", [(s["name"], s["rankDays"], s["bestRank"], s["top10"]) for s in sorted(shops, key=lambda x: (-x["rankDays"], x["bestRank"] or 99))[:8]])
    print("city stat", sorted([(c, sum(1 for s in shops if s["city"] == c), round(sum(s["redeemAmt"] for s in shops if s["city"] == c), 2),
                                round(sum(s["score"] for s in shops if s["city"] == c) / max(1, sum(1 for s in shops if s["city"] == c)), 1))
                               for c in data["cities"]], key=lambda x: -x[2]))


if __name__ == "__main__":
    main()
