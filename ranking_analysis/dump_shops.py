# -*- coding: utf-8 -*-
"""一次性诊断脚本：抓 queryShopsV2 原始门店列表（含全部字段），核对「后台 76 家 vs 名单 85 家」。

页面加载本身就会发签过名的 shopdiy ajax，复用同一页面上下文里的新鲜 mtgsig 调 1 次 queryShopsV2。
只读、单次、不重放。
"""
import json
import os
import sys
import urllib.parse

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from common.browser import ensure_playwright_node, launch_browser

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "reports", "shops_raw_v2.json")


def main():
    ensure_playwright_node()
    from playwright.sync_api import sync_playwright

    auth = os.path.join(ROOT, "auth", "auth.json")
    sig_holder = []
    with sync_playwright() as p:
        b = launch_browser(p, headless=False, maximize=True)
        ctx = b.new_context(storage_state=auth, viewport=None)
        pg = ctx.new_page()

        def on_req(r):
            if "mtgsig=" in r.url and "dianping.com" in r.url and not sig_holder:
                q = urllib.parse.parse_qs(urllib.parse.urlparse(r.url).query)
                if q.get("mtgsig"):
                    sig_holder.append(q["mtgsig"][0])

        pg.on("request", on_req)
        pg.goto("https://e.dianping.com/shopdiy-node/report", wait_until="domcontentloaded", timeout=60000)
        for _ in range(12):
            pg.wait_for_timeout(1500)
            if sig_holder:
                break
        sig = sig_holder[0] if sig_holder else ""
        print("got sig:", bool(sig))
        url = ("https://e.dianping.com/shopdiy/common/ajax/queryShopsV2"
               "?yodaReady=h5&csecplatform=4&csecversion=4.3.0&mtgsig=" + urllib.parse.quote(sig))
        res = pg.evaluate(
            """async (u)=>{try{const x=await fetch(u,{credentials:'include'});
                 return {s:x.status,t:await x.text()};}catch(e){return {s:-1,t:String(e)}}}""",
            url,
        )
        try:
            body = json.loads(res["t"])
        except Exception:
            body = {"_raw": res["t"][:500]}
        b.close()

    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    json.dump({"status": res["s"], "body": body}, open(OUT, "w", encoding="utf-8"),
              ensure_ascii=False, indent=1)
    lst = ((body.get("msg") or {}).get("list") or []) if isinstance(body, dict) else []
    print("status", res["s"], "code", body.get("code") if isinstance(body, dict) else None,
          "msg", str(body.get("message") or body.get("msg"))[:80] if isinstance(body, dict) else "",
          "count", len(lst))
    print("saved", OUT)


if __name__ == "__main__":
    main()
