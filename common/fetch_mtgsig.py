"""
用已保存的 auth.json 登录态打开报表页，拦截页面请求里的 mtgsig 参数。
不产生登录态，只补抓 mtgsig 到 credentials.json。

用法: python common/fetch_mtgsig.py
"""
import os, re, json, time
import playwright as _pw
from playwright.sync_api import sync_playwright

_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
AUTH = os.path.join(_ROOT, "auth", "auth.json")
CRED = os.path.join(_ROOT, "auth", "credentials.json")
REPORT_URL = "https://e.dianping.com/shopdiy-node/report"

# 本机 playwright 缺 driver/node.exe 时用外部 node 兜底
_d = os.path.join(os.path.dirname(_pw.__file__), "driver")
if not os.path.exists(os.path.join(_d, "node.exe")):
    os.environ.setdefault("PLAYWRIGHT_NODEJS_PATH", os.path.expandvars(r"%USERPROFILE%\.workbuddy\binaries\node\versions\22.22.2-6\node.exe"))


def save_mtgsig(sig):
    data = {}
    if os.path.exists(CRED):
        try:
            data = json.load(open(CRED, encoding="utf-8"))
        except Exception:
            pass
    data["mtgsig"] = sig
    data["update_time"] = time.strftime("%Y-%m-%d %H:%M:%S")
    with open(CRED, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    print(f"[OK] mtgsig 已保存 (长度 {len(sig)}): {sig[:60]}...")


def main():
    if not os.path.exists(AUTH):
        print("[ERROR] 未找到 auth.json，请先运行 credentials.py 登录")
        return
    captured = []

    def on_request(req):
        url = req.url
        if "mtgsig=" in url:
            m = re.search(r"mtgsig=([^&]+)", url)
            if m and m.group(1) not in captured:
                captured.append(m.group(1))
                print(f"[捕获] {url[:70]}... -> mtgsig 长度 {len(m.group(1))}")

    with sync_playwright() as p:
        browser = p.chromium.launch(channel="msedge", headless=False, args=["--start-maximized"])
        ctx = browser.new_context(storage_state=AUTH, no_viewport=True)
        page = ctx.new_page()
        page.on("request", on_request)
        print("正在打开报表页，等待页面自动请求（最多 45 秒）...")
        try:
            page.goto(REPORT_URL, wait_until="domcontentloaded", timeout=30000)
        except Exception as e:
            print(f"goto 提示: {e}")
        deadline = time.time() + 45
        while time.time() < deadline and not captured:
            page.wait_for_timeout(1000)
        # 若还没抓到，尝试点几个可能触发刷新的元素
        if not captured:
            print("未捕获到，尝试点击'重试'按钮...")
            for sel in ["text=重试", "button:has-text('重试')"]:
                try:
                    page.click(sel, timeout=3000)
                    page.wait_for_timeout(5000)
                    break
                except Exception:
                    pass
        # 仍未抓到则让用户手动刷新
        if not captured:
            print("\n请在打开的 Edge 窗口里手动刷新报表页 (F5)，等待最多 30 秒...")
            deadline = time.time() + 30
            while time.time() < deadline and not captured:
                page.wait_for_timeout(1000)
        try:
            print("页面文本:", page.locator("body").inner_text(timeout=5000)[:150])
        except Exception:
            pass
        browser.close()

    if captured:
        save_mtgsig(captured[0])
    else:
        print("[WARNING] 仍未捕获到 mtgsig")


if __name__ == "__main__":
    main()
