# -*- coding: utf-8 -*-
"""近 N 天「榜单分析」逐日采集（区间 > 7 天时用）。

实测（2026-12-14）：
- /gateway/adviser/data 的 date 传区间只会返回**区间末日**一天；
  传单日 `date=YYYY-MM-DD,YYYY-MM-DD` 则精确返回该日的历史快照（12-13 单日 == 区间抓取里的 12-13，0 差异）。
- 所以 30 天要按天循环：每天 × 每个有效榜单 1 次多门店请求。
- 大众点评「好评榜 / 热门榜」实测全月无上榜（官方 7 天导出也 0 行），默认跳过。

防封：每次请求后等待（默认 3 秒）；每完成一天立即保存检查点，支持中断后续跑。
产物：reports/all_shops_raw_<起>_<止>_daily.json
"""
import datetime as dt
import json
import os
import random
import re
import time

from .all_shops import REPORTS, load_roster, list_boards, fetch_multi
from .client import RankingClient

# 实际会有上榜记录的 4 个榜单（平台+榜单名称）：美团好评/人气/销量 + 点评销量；
# 点评好评榜/热门榜实测不上榜，默认跳过。
SKIP_PROBE = ("大众点评好评榜", "大众点评热门榜")


def _days(begin, end):
    b = dt.date.fromisoformat(begin)
    e = dt.date.fromisoformat(end)
    out = []
    while b <= e:
        out.append(b.isoformat())
        b += dt.timedelta(days=1)
    return out


def _key(platform, rank_id, cat_id):
    return f"{platform}|{rank_id}|{cat_id}"


def _output_path(begin, end, tag=None):
    return os.path.join(
        REPORTS,
        f"all_shops_raw_{begin}_{end}{('_' + tag) if tag else ''}_daily.json",
    )


def _save(out, fp):
    os.makedirs(os.path.dirname(fp), exist_ok=True)
    tmp = fp + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, indent=1)
    os.replace(tmp, fp)


def crawl_days(begin, end, shops=None, sleep=3.0, log=print, skip_boards=SKIP_PROBE,
               raw_in=None, tag=None, resume=True, probe_skipped=False):
    """逐日抓有效榜单的多门店表。

    sleep: 每次请求后的等待秒数，默认 3 秒；另加 0~0.5 秒随机抖动。
    resume: 默认读取当日任务已有检查点，已完成日期直接跳过。
    probe_skipped: 是否抽样验证被跳过的点评好评/热门榜（每榜 3 次，共 6 次请求）。
    """
    roster = shops if shops is not None else load_roster()
    ids = [s["shopId"] for s in roster]
    date_list = _days(begin, end)
    fp = _output_path(begin, end, tag)

    base_out = {
        "begin": begin, "end": end, "tag": tag or "",
        "shops": [{"shopId": s["shopId"], "name": s.get("officialName") or s.get("name", ""),
                   "mtShopId": s.get("mtShopId") or s["shopId"], "cityId": s.get("cityId")}
                  for s in roster],
        "boards": [], "days": {}, "bad": [], "areas": {}, "probe_skip": {},
    }

    prev = None
    if resume and os.path.exists(fp):
        try:
            p = json.load(open(fp, encoding="utf-8"))
            old_ids = {x["shopId"] for x in p.get("shops") or []}
            if p.get("begin") == begin and p.get("end") == end and old_ids == set(ids):
                prev = p
                log(f"发现检查点：已完成 {len(prev.get('days') or {})}/{len(date_list)} 天，将续跑")
        except Exception as e:
            log(f"检查点读取失败，忽略并重跑：{e}")

    # 榜单目录 / 地区名优先复用已有原始档，避免额外请求。
    cached = None
    for cand in ([raw_in] if raw_in else []) + ([fp] if prev else []) + [
        os.path.join(REPORTS, f"all_shops_raw_{begin}_{end}.json"),
        os.path.join(REPORTS, "all_shops_raw_2026-12-07_2026-12-13.json"),
    ]:
        if cand and os.path.exists(cand):
            try:
                cached = json.load(open(cand, encoding="utf-8"))
                break
            except Exception:
                pass

    if prev is None:
        out = base_out
        if cached and cached.get("areas"):
            out["areas"] = {k: v for k, v in cached["areas"].items() if k in set(ids)}
    else:
        out = prev
        out["shops"] = base_out["shops"]
        out["tag"] = tag or ""
        for k, v in base_out.items():
            out.setdefault(k, v)

    def pause():
        # 固定等待 + 小幅抖动，避免机械化等间隔请求。
        time.sleep(sleep + random.uniform(0, 0.5))

    with RankingClient() as cli:
        boards = out.get("boards") or (cached or {}).get("boards") or list_boards(cli, ids[0])
        out["boards"] = boards

        # 每个合并后的榜单取一个代表（含 platform/rank_id/cat_id）。
        # 注意：美团和点评有同名榜单，必须按（平台, 榜单名称）区分。
        rep = {}
        for b in boards:
            rep.setdefault((b["platform"], b["board"]), b)
        skip_names = set(skip_boards or ())
        active = [k for k in rep if k[1] not in skip_names]
        skipped = [k for k in rep if k[1] in skip_names]
        expected = {_key(rep[k]["platform"], rep[k]["rank_id"], rep[k]["cat_id"]) for k in active}

        def done(day):
            d = out["days"].get(day) or {}
            return expected.issubset(set(d.keys()))

        label = lambda k: f"{'点评' if k[0] == 1 else '美团'}·{k[1]}"
        log(f"逐日抓取 {len(date_list)} 天 × {len(active)} 榜："
            + "、".join(label(k) for k in active))
        log(f"请求间隔约 {sleep:.1f} 秒（另加随机抖动）")

        alive = [sid for sid in ids if sid not in set(out.get("bad") or [])]
        done_days = [d for d in date_list if done(d)]
        log(f"已完成 {len(done_days)} 天，剩余 {len(date_list) - len(done_days)} 天")

        for day in date_list:
            if done(day):
                continue

            # 兼容已抓了部分榜单的检查点：只补当天缺失的榜单，不重复请求。
            day_out = dict(out["days"].get(day) or {})
            for bk in active:
                b = rep[bk]
                key = _key(b["platform"], b["rank_id"], b["cat_id"])
                if key in day_out:
                    continue
                for _ in range(4):
                    code, msg, rows = fetch_multi(cli, alive, b, f"{day},{day}", sleep)
                    pause()
                    if code == 200:
                        ranked = [r for r in rows
                                  if any(r.get(x) is not None
                                         for x in ("city_ranking", "district_ranking", "region_ranking"))]
                        day_out[key] = {
                            "board": b["board"], "platform": b["platform"],
                            "total": len(rows), "rows": ranked,
                        }
                        break
                    m = re.search(r"noRightsShop\.(\d+)", str(msg))
                    if not m:
                        log(f"  ! {day} {label(bk)} code={code} msg={msg}")
                        break
                    sid = m.group(1)
                    if sid not in out["bad"]:
                        out["bad"].append(sid)
                    alive = [s for s in alive if s != sid]
                    _save(out, fp)
                    log(f"  ! 剔除无榜单权限门店 {sid}，剩余 {len(alive)} 家")

            # 保存已完成部分；只有四个榜单都齐才计入完成天数。
            out["days"][day] = day_out
            out["updated_at"] = dt.datetime.now().isoformat(timespec="seconds")
            _save(out, fp)
            completed = sum(1 for d in date_list if done(d))
            n = sum(len(v["rows"]) for v in day_out.values())
            state = "完成" if done(day) else f"部分 {len(day_out)}/{len(active)} 榜"
            log(f"  {day} 上榜 {n} 条（{completed}/{len(date_list)}，{state}）")

        if probe_skipped and skipped and date_list:
            sample = sorted({date_list[0], date_list[len(date_list) // 2], date_list[-1]})
            for bk in skipped:
                b = rep[bk]
                hit = 0
                for day in sample:
                    code, msg, rows = fetch_multi(cli, alive, b, f"{day},{day}", sleep)
                    pause()
                    if code == 200:
                        hit += sum(1 for r in rows
                                   if any(r.get(x) is not None
                                          for x in ("city_ranking", "district_ranking", "region_ranking")))
                out["probe_skip"][label(bk)] = {"sample_days": sample, "ranked_rows": hit}
                log(f"  抽样 {label(bk)}: {sample} 上榜 {hit} 行")

    _save(out, fp)
    log("原始数据：" + fp)
    return out, fp


if __name__ == "__main__":
    import sys
    b = sys.argv[1] if len(sys.argv) > 1 else "2026-11-14"
    e = sys.argv[2] if len(sys.argv) > 2 else "2026-12-13"
    crawl_days(b, e)
