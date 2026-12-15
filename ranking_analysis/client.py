# -*- coding: utf-8 -*-
"""榜单分析（经营参谋 → 榜单分析）客户端。

关键结论（实测 2026-12-14）：
- 页面：https://g.dianping.com/app/merchant-manage-advice-pc-static/advice-ranking-analysis.html
- 接口：GET https://e.dianping.com/gateway/adviser/data
        公共参数 device=pc & source=1 & pageType=shopRankDataInfo
        **必须带 device=pc**，否则返回 code:6 device参数异常
- 签名：mtgsig 由页面 H5guard 生成，必须从页面请求里取新鲜值，且在浏览器上下文 fetch；
        纯 requests 直接调会 401。
- platform：榜单必须用 1/2（点评/美团），传 0 返回空列表。
- 多门店（shopRankMultiShopTable）要求所有 shopIds 都归属本账号且有榜单权限，
        新关联门店「第二天才生效」，否则 code:10009 noRightsShop.xxx。
"""

import os
import json
import time

IMPORT_TIMEOUT = 35000


def _ensure_node():
    """本机 playwright 可能缺 driver/node.exe，指外部 Node 兜底。"""
    try:
        import playwright as _pw
    except ImportError:
        raise RuntimeError("未安装 playwright")
    d = os.path.join(os.path.dirname(_pw.__file__), "driver")
    if not os.path.exists(os.path.join(d, "node.exe")):
        for cand in (
            os.path.expandvars(r"%USERPROFILE%\.workbuddy\binaries\node\versions\22.22.2-6\node.exe"),
            r"C:\Program Files\nodejs\node.exe",
        ):
            if os.path.exists(cand):
                os.environ.setdefault("PLAYWRIGHT_NODEJS_PATH", cand)
                break


API = "https://e.dianping.com/gateway/adviser/data"
PAGE = "https://g.dianping.com/app/merchant-manage-advice-pc-static/advice-ranking-analysis.html"


class RankingClient:
    def __init__(self, auth_file=None, headless=False):
        root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        self.auth_file = auth_file or os.path.join(root, "auth", "auth.json")
        self.headless = headless
        self._pw = None
        self._browser = None
        self._page = None
        self._sig = None
        self._seen = []

    # ---------- 会话 ----------
    def open(self):
        _ensure_node()
        from playwright.sync_api import sync_playwright
        if not os.path.exists(self.auth_file):
            raise RuntimeError("缺少登录态 auth/auth.json，请先跑 common/credentials.py")
        self._pw = sync_playwright().start()
        try:
            self._browser = self._pw.chromium.launch(
                channel="msedge", headless=self.headless, args=["--start-maximized"]
            )
        except Exception:
            self._browser = self._pw.chromium.launch(headless=self.headless)
        ctx = self._browser.new_context(storage_state=self.auth_file, viewport=None)
        self._page = ctx.new_page()
        self._page.on(
            "request",
            lambda r: self._seen.append(r.url) if "mtgsig=" in r.url and "dianping.com" in r.url else None,
        )
        self._page.goto(PAGE, wait_until="domcontentloaded", timeout=IMPORT_TIMEOUT)
        for _ in range(12):
            if self._seen:
                break
            self._page.wait_for_timeout(1000)
        if not self._seen:
            raise RuntimeError("未从页面取到 mtgsig（登录态可能已过期，请跑 credentials.py --force）")
        self._sig = self._seen[-1].split("mtgsig=")[1].split("&")[0]
        return self

    def close(self):
        try:
            if self._browser:
                self._browser.close()
        finally:
            if self._pw:
                self._pw.stop()
            self._browser = None
            self._page = None
            self._sig = None

    def __enter__(self):
        return self.open()

    def __exit__(self, *a):
        self.close()

    # ---------- 请求 ----------
    def _get(self, params):
        q = "&".join(f"{k}={v}" for k, v in params.items())
        url = (
            f"{API}?device=pc&source=1&pageType=shopRankDataInfo&{q}"
            f"&yodaReady=h5&csecplatform=4&csecversion=4.3.0&mtgsig={self._sig}"
        )
        res = self._page.evaluate(
            """async (u)=>{try{const x=await fetch(u,{credentials:'include'});
                 return {s:x.status,t:await x.text()};}catch(e){return {s:-1,t:String(e)}}}""",
            url,
        )
        try:
            return json.loads(res["t"])
        except Exception:
            return {"code": -1, "msg": "非JSON", "_raw": res["t"][:300]}

    @staticmethod
    def _comp(resp, marker):
        for c in resp.get("data") or []:
            if c.get("uniqueMarker") == marker:
                return c
        return None

    # ---------- 业务 ----------
    def get_tabs(self, shop_id, platform=2):
        """返回 [(rank_id, 榜单名, category_id)]"""
        r = self._get(
            {"shopIds": shop_id, "platform": platform, "componentId": "shopRankCategoryInfo"}
        )
        tabs = []
        c = self._comp(r, "shopRankCategoryInfo")
        for t in (c or {}).get("body", {}).get("datas") or []:
            kids = t.get("children") or []
            cat = kids[0]["id"] if kids else ""
            tabs.append((t["id"], t["name"], cat))
        return tabs

    def get_overview(self, shop_id, rank_id, category_id, date, platform=2):
        """返回三个层级卡片：[{name, value, subValue, typeId}]"""
        r = self._get(
            {
                "shopIds": shop_id,
                "platform": platform,
                "date": date,
                "rank_id": rank_id,
                "category_id": category_id,
            }
        )
        c = self._comp(r, "shopRankAreaRankInfoPC")
        if not c:
            return []
        cards = (c.get("body") or {}).get("summaryData", {}).get("data") or []
        return [
            {
                "name": x.get("name"),
                "value": x.get("value"),
                "subValue": x.get("subValue"),
                "typeId": x.get("typeId"),
            }
            for x in cards
        ]

    def get_table(self, shop_id, rank_id, category_id, date, type_id=1, page_size=50, platform=2):
        """返回榜单详情行 [{ranking, shop_name, score_desc, dp_shop_id}]"""
        r = self._get(
            {
                "shopIds": shop_id,
                "platform": platform,
                "date": date,
                "rank_id": rank_id,
                "category_id": category_id,
                "componentId": "shopRankTable",
                "typeIds": type_id,
                "pageNum": 0,
                "pageSize": page_size,
            }
        )
        c = self._comp(r, "shopRankTable")
        if not c:
            return []
        return (c.get("body") or {}).get("tr") or []


def collect(shop_id, begin, end, platform=2, sleep=1.5, log=print):
    """一次会话采集全部榜单数据。返回结构化 dict。"""
    date = f"{begin},{end}"
    out = {"shop": str(shop_id), "date": date, "ranks": {}}
    with RankingClient() as cli:
        tabs = cli.get_tabs(shop_id, platform)
        if not tabs:
            log("未取到榜单分类（该门店可能无榜单权限）")
            return out
        log(f"榜单分类 {len(tabs)} 个：" + "、".join(t[1] for t in tabs))
        for rank_id, name, cat in tabs:
            cards = cli.get_overview(shop_id, rank_id, cat, date, platform)
            time.sleep(sleep)
            item = {"rank_id": rank_id, "category_id": cat, "cards": cards, "tables": {}}
            for tid in (1, 2, 3):
                tid_name = next((c["name"] for c in cards if c.get("typeId") == tid), f"层级{tid}")
                rows = cli.get_table(shop_id, rank_id, cat, date, tid, platform=platform)
                item["tables"][tid_name] = rows
                log(f"  {name} / {tid_name}: {len(rows)} 行")
                time.sleep(sleep)
            out["ranks"][name] = item
    return out


if __name__ == "__main__":
    import sys

    shop = sys.argv[1] if len(sys.argv) > 1 else "1449960292"
    b = sys.argv[2] if len(sys.argv) > 2 else "2026-12-07"
    e = sys.argv[3] if len(sys.argv) > 3 else "2026-12-13"
    data = collect(shop, b, e)
    p = os.path.join(os.path.dirname(os.path.abspath(__file__)), "reports")
    os.makedirs(p, exist_ok=True)
    fp = os.path.join(p, f"raw_{shop}_{b}_{e}.json")
    json.dump(data, open(fp, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print("原始数据:", fp)
