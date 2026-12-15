# -*- coding: utf-8 -*-
"""抓取 76 家校区近 30 天逐日「新增好评数」（评价统计 reviewAnalysisV2 日趋势）。

- 接口：GET /gateway/adviser/data?pageType=reviewAnalysisV2&componentId=reviewAnalysisV2PCTendency
        &typeIds=6&sortAttr=good_review_new_cnt&date=起,止&platform=0&shopIds=<单店>
- 复用 RankingClient 的 Edge 会话 + 页面新鲜 mtgsig；逐店保存检查点，中断可续跑。
- 重要：经营评分导出里的「近30天内新增好评数」是评分项得分（0/2/4/6/8/10/15 封顶），
  不是真实条数；真实条数用本接口逐日序列汇总。
"""
import os, sys, json, time, random, datetime

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
from ranking_analysis.client import RankingClient, API


def _load_config():
    fp = os.environ.get("DASHBOARD_CONFIG") or os.path.join(ROOT, "config.json")
    if not os.path.exists(fp):
        raise SystemExit("缺少 config.json：请复制 config/config.example.json 为 config.json")
    cfg = json.load(open(fp, encoding="utf-8"))
    base = lambda x: x if os.path.isabs(x) else os.path.join(ROOT, x)
    return cfg, {k: base(v) for k, v in cfg["paths"].items()}


CFG, PATHS = _load_config()
BEGIN = CFG.get("begin", "2026-11-14")
END = CFG.get("end") or (datetime.date.fromisoformat(BEGIN) + datetime.timedelta(days=29)).isoformat()
OUT_DIR = os.path.join(ROOT, CFG.get("out_dir", "output"))
OUT_FP = PATHS["review_daily"]
SLEEP = 3.5  # 每次请求后固定等待 + 0~0.5s 抖动


def log(*a):
    print(time.strftime("%H:%M:%S"), *a, flush=True)


def load_shops():
    roster_fp = os.path.join(ROOT, "ranking_analysis", "shops.json")
    if not os.path.exists(roster_fp):
        roster_fp = os.path.join(ROOT, "ranking_analysis", "shops.example.json")
    roster = json.load(open(roster_fp, encoding="utf-8"))
    return [(str(s["shopId"]), s.get("officialName") or s.get("name") or str(s["shopId"])) for s in roster]


def get_trend(cli, sid):
    q = (
        "pageType=reviewAnalysisV2&typeIds=6&componentId=reviewAnalysisV2PCTendency"
        "&sortAttr=good_review_new_cnt"
        f"&date={BEGIN},{END}&platform=0&shopIds={sid}"
    )
    url = (
        API + "?device=pc&source=1&" + q
        + "&yodaReady=h5&csecplatform=4&csecversion=4.3.0&mtgsig=" + cli._sig
    )
    res = cli._page.evaluate(
        """async (u)=>{try{const x=await fetch(u,{credentials:'include'});
             return {s:x.status,t:await x.text()};}catch(e){return {s:-1,t:String(e)}}}""",
        url,
    )
    try:
        return json.loads(res["t"])
    except Exception:
        return {"code": -1, "msg": "非JSON:" + str(res["t"])[:120]}


def parse(resp):
    for c in resp.get("data") or []:
        if c.get("uniqueMarker") != "reviewAnalysisV2PCTendency":
            continue
        body = c.get("body") or {}
        x = body.get("xAxis") or []
        series = body.get("series") or []
        if not x or not series:
            return None
        s = next((t for t in series if "新增好评" in str(t.get("name", ""))), series[0])
        data = s.get("data") or []
        if len(data) != len(x):
            return None
        vals = []
        for v in data:
            try:
                vals.append(int(round(float(v))))
            except Exception:
                vals.append(0)
        return {"x": x, "vals": vals}
    return None


def main():
    d0, d1 = datetime.date.fromisoformat(BEGIN), datetime.date.fromisoformat(END)
    dates = [(d0 + datetime.timedelta(days=i)).isoformat() for i in range((d1 - d0).days + 1)]
    expect_x = [f"{int(d[5:7])}/{int(d[8:10])}" for d in dates]
    shops = load_shops()
    out = json.load(open(OUT_FP, encoding="utf-8")) if os.path.exists(OUT_FP) else {
        "period": [BEGIN, END], "dates": dates, "shops": {}, "bad": [],
        "updated_at": None,
    }
    todo = [(sid, name) for sid, name in shops if sid not in out["shops"]]
    log(f"目标 {len(shops)} 家，已完成 {len(out['shops'])} 家，剩余 {len(todo)} 家，间隔约 {SLEEP}s")

    cli = RankingClient(headless=True)
    cli.open()
    try:
        done = 0
        for sid, name in todo:
            for attempt in range(3):
                resp = get_trend(cli, sid)
                code = resp.get("code")
                if code == 200:
                    p = parse(resp)
                    if not p:
                        log(f"  ! {sid} {name} 返回为空，重试 {attempt + 1}")
                    else:
                        if p["x"] != expect_x:
                            log(f"  ! {sid} xAxis 不一致：{p['x'][:3]}..{p['x'][-2:]}，按顺序对齐")
                        out["shops"][sid] = {"name": name, "vals": p["vals"], "x": p["x"]}
                        out["updated_at"] = datetime.datetime.now().isoformat(timespec="seconds")
                        json.dump(out, open(OUT_FP, "w", encoding="utf-8"), ensure_ascii=False)
                        done += 1
                        if done % 10 == 0 or done == len(todo):
                            log(f"  进度 {done}/{len(todo)}：{name} 30天新增好评 {sum(p['vals'])}")
                        break
                elif code in (401, 403) or "登录" in str(resp.get("msg", "")):
                    log(f"  !! 认证异常 code={code} msg={resp.get('msg')}，停止")
                    raise SystemExit(2)
                else:
                    log(f"  ! {sid} {name} code={code} msg={resp.get('msg')}，重试 {attempt + 1}")
                time.sleep(SLEEP)
            else:
                if sid not in out["bad"]:
                    out["bad"].append(sid)
                json.dump(out, open(OUT_FP, "w", encoding="utf-8"), ensure_ascii=False)
                log(f"  ! {sid} {name} 连续失败，跳过")
            time.sleep(SLEEP + random.random() * 0.5)
    finally:
        cli.close()
    log(f"完成：成功 {len(out['shops'])} 家，失败 {len(out['bad'])} 家，文件 {OUT_FP}")


if __name__ == "__main__":
    main()
