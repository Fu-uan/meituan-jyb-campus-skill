"""
美团经营宝凭证获取模块

=== 功能说明 ===
通过 Playwright 启动浏览器，拦截美团经营宝页面的网络请求，
从请求 URL 中正则提取 mtgsig 签名参数，并收集登录 Cookie。

=== 凭证文件 ===
| 文件 | 路径 | 作用 | 有效期 |
|------|------|------|--------|
| auth.json | auth/ | Playwright 登录态，可复用 | 数天~数周 |
| credentials.json | auth/ | Cookie + mtgsig | 会过期，需定期更新 |

=== 凭证说明 ===
- Cookie: 登录态验证，包含用户身份信息
- mtgsig: 签名参数，内含时间戳，每次请求都会变化

=== 命令行用法 ===
    python common/credentials.py              # 首次运行：扫码登录 → 获取凭证
    python common/credentials.py --force     # 强制重新登录（清除已有登录态）
    python common/credentials.py -f           # 同上，简写

环境变量：
    HEADLESS=true python common/credentials.py    # 无头模式（服务器部署）

=== 核心流程 ===
1. 检查 auth.json 是否存在
   - 存在 → 加载登录态，访问报表页面
   - 不存在 → 打开浏览器登录页面，等待用户扫码
2. 设置网络响应拦截器，监听 getBoardReport/getBigBoardData 请求
3. 从捕获的请求 URL 中正则提取 mtgsig
4. 收集 dianping.com/meituan.com 域名的所有 Cookie
5. 保存登录态到 auth.json，凭证到 credentials.json

=== 被其他模块调用方式 ===
from common.credentials import load_credentials, save_credentials

cookie, mtgsig = load_credentials()     # 加载凭证
save_credentials(cookie, mtgsig)        # 保存凭证
"""

import json
import time
import re
import os
from playwright.sync_api import sync_playwright
from playwright_stealth import Stealth

# 本机 playwright 安装不完整（缺 driver/node.exe），指定外部 Node 兜底。
# 若 playwright 自带 node.exe 则无需此设置。
try:
    import playwright as _pw
    _pw_driver = os.path.join(os.path.dirname(_pw.__file__), "driver")
    if not os.path.exists(os.path.join(_pw_driver, "node.exe")):
        _node = os.path.expandvars(r"%USERPROFILE%\.workbuddy\binaries\node\versions\22.22.2-6\node.exe")
        if os.path.exists(_node):
            os.environ.setdefault("PLAYWRIGHT_NODEJS_PATH", _node)
except ImportError:
    pass


# 获取项目根目录（meituan/）
_PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
AUTH_ROOT_DIR = os.path.join(_PROJECT_ROOT, "auth")
ACCOUNTS_DIR = os.path.join(AUTH_ROOT_DIR, "accounts")
CREDENTIALS_FILE = os.path.join(AUTH_ROOT_DIR, "credentials.json")
AUTH_STATE_FILE = os.path.join(AUTH_ROOT_DIR, "auth.json")

_ACCOUNT_ALIASES = {
    "": "本部",
    "default": "本部",
    "1": "本部",
    "账号1": "本部",
    "account1": "本部",
    "本部": "本部",
    "2": "广分",
    "账号2": "广分",
    "account2": "广分",
    "广分": "广分",
    "广州": "广分",
    "广州分校": "广分",
}


def normalize_account_name(account: str = None) -> str:
    """规范化账号名称（支持 1/账号1/default -> 本部，2/账号2/广州 -> 广分）。"""
    raw = (account or "").strip()
    return _ACCOUNT_ALIASES.get(raw.lower(), _ACCOUNT_ALIASES.get(raw, raw or "本部"))


def get_account_paths(account: str = None):
    """返回指定账号隔离存储的 (credentials.json路径, auth.json路径)。"""
    acc = normalize_account_name(account)
    acc_dir = os.path.join(ACCOUNTS_DIR, acc)
    return (
        os.path.join(acc_dir, "credentials.json"),
        os.path.join(acc_dir, "auth.json"),
    )


def list_available_accounts():
    """列出本机已保存有效凭证的账号列表（本部优先，其次广分，再其余账号）。"""
    found = []
    if os.path.isdir(ACCOUNTS_DIR):
        for name in sorted(os.listdir(ACCOUNTS_DIR)):
            cred_fp = os.path.join(ACCOUNTS_DIR, name, "credentials.json")
            if os.path.isfile(cred_fp):
                try:
                    d = json.load(open(cred_fp, "r", encoding="utf-8"))
                    if d.get("cookie") and d.get("mtgsig"):
                        found.append(name)
                except Exception:
                    pass
    # 兼容旧版单账号 auth/credentials.json，自动视作「本部」
    if "本部" not in found and os.path.isfile(CREDENTIALS_FILE):
        try:
            d = json.load(open(CREDENTIALS_FILE, "r", encoding="utf-8"))
            if d.get("cookie") and d.get("mtgsig"):
                found.insert(0, "本部")
        except Exception:
            pass

    order = ["本部", "广分"]
    found.sort(key=lambda x: (order.index(x) if x in order else 99, x))
    return found


def stealth_config(page):
    """
    配置 stealth 模式

    使用 playwright-stealth 隐藏自动化特征：
    - 伪造 webdriver 属性
    - 伪造 navigator 属性
    - 伪造浏览器指纹
    - 隐藏自动化控制条

    目的：防止美团风控检测到自动化访问
    """
    stealth = Stealth()
    stealth.apply_stealth_sync(page)


def check_login_status(context) -> bool:
    """
    检查是否已登录

    通过检查 Cookie 中是否包含登录凭证：
    - edper: 大众点评登录凭证
    - JSESSIONID: 通用会话标识

    Returns:
        True: 已登录
        False: 未登录
    """
    cookies = context.cookies()
    cookie_dict = {c['name']: c['value'] for c in cookies}
    return 'edper' in cookie_dict or 'JSESSIONID' in cookie_dict


def fetch_credentials(account: str = None):
    """
    获取 Cookie 和 mtgsig 的核心逻辑（支持多账号隔离存储）

    Args:
        account: 账号名（如 '本部'、'广分'，默认 '本部'）

    Returns:
        tuple: (cookie_str, mtgsig, need_relogin)
    """
    acc = normalize_account_name(account)
    _, auth_state_file = get_account_paths(acc)
    # 兼容旧版单账号：本部若尚未迁移到 accounts/本部/，自动复用根目录 auth/auth.json
    if acc == "本部" and not os.path.exists(auth_state_file) and os.path.exists(AUTH_STATE_FILE):
        auth_state_file = AUTH_STATE_FILE
    use_existing_auth = os.path.exists(auth_state_file)

    with sync_playwright() as p:
        # 优先用系统 Edge；未安装时回退到 Playwright 自带 Chromium。
        # 窗口最大化 + no_viewport：登录页较宽，固定 1280x720 会让输入框
        # 溢出到视口右侧导致点不到，必须用真实屏幕尺寸。
        try:
            browser = p.chromium.launch(channel="msedge", headless=False, args=["--start-maximized"])
            print(f"[{acc}] 使用浏览器: Microsoft Edge（最大化窗口）")
        except Exception:
            browser = p.chromium.launch(headless=False, args=["--start-maximized"])
            print(f"[{acc}] 使用浏览器: Playwright Chromium（未检测到 Edge，最大化窗口）")

        if use_existing_auth:
            print(f"[{acc}] 检测到已保存的登录态，正在加载...")
            context = browser.new_context(storage_state=auth_state_file, no_viewport=True)
        else:
            context = browser.new_context(no_viewport=True)

        page = context.new_page()
        stealth_config(page)

        mtgsig_captured = []

        def handle_response(response):
            url = response.url
            if "getBoardReport" in url or "getBigBoardData" in url:
                print(f"捕获到目标请求: {url[:80]}...")
                mtgsig_match = re.search(r'mtgsig=([^&]+)', url)
                if mtgsig_match:
                    mtgsig_captured.append(mtgsig_match.group(1))
                    print(f"[OK] mtgsig 捕获成功 (长度: {len(mtgsig_captured[-1])})")

        page.on("response", handle_response)
        print("拦截器已设置，等待捕获 mtgsig...")

        if use_existing_auth:
            print("正在访问页面...")
            page.goto("https://e.dianping.com/shopdiy-node/report", wait_until="domcontentloaded", timeout=30000)

            if not check_login_status(context):
                print("登录态已过期，需要重新登录")
                browser.close()
                return None, None, True

            print("登录态有效，等待页面加载...")
            time.sleep(5)
        else:
            print("正在访问登录页面...")
            page.goto("https://e.dianping.com/shopdiy-node/report", wait_until="domcontentloaded", timeout=60000)

            print("\n" + "="*60)
            print("请在浏览器中完成登录（扫码或账号密码）")
            print("="*60)

            max_wait = 300
            start_time = time.time()

            while time.time() - start_time < max_wait:
                if check_login_status(context):
                    print("\n登录成功！正在跳转报表页面...")
                    page.goto("https://e.dianping.com/shopdiy-node/report", wait_until="networkidle", timeout=60000)
                    time.sleep(5)
                    break
                time.sleep(1)
            else:
                print("登录超时！")
                browser.close()
                return None, None, False

        cookies = context.cookies()
        cookie_list = []
        for c in cookies:
            domain = c.get('domain', '')
            if 'dianping.com' in domain or 'meituan.com' in domain:
                cookie_list.append(f"{c['name']}={c['value']}")
        cookie_str = "; ".join(cookie_list)

        mtgsig = mtgsig_captured[0] if mtgsig_captured else None

        print(f"[{acc}] 正在保存登录态...")
        _, target_auth_file = get_account_paths(acc)
        os.makedirs(os.path.dirname(target_auth_file), exist_ok=True)
        context.storage_state(path=target_auth_file)
        if acc == "本部":
            os.makedirs(os.path.dirname(AUTH_STATE_FILE), exist_ok=True)
            context.storage_state(path=AUTH_STATE_FILE)

        browser.close()

        return cookie_str, mtgsig, False


def save_credentials(cookie: str, mtgsig: str = "", account: str = None):
    """
    保存凭证到对应账号目录（auth/accounts/<账号>/credentials.json）。
    若账号为「本部」，同时同步一份到根目录 auth/credentials.json 以兼容旧模块。
    """
    acc = normalize_account_name(account)
    cred_file, _ = get_account_paths(acc)
    os.makedirs(os.path.dirname(cred_file), exist_ok=True)

    existing = {}
    for candidate in (cred_file, CREDENTIALS_FILE if acc == "本部" else ""):
        if candidate and os.path.exists(candidate):
            try:
                with open(candidate, "r", encoding="utf-8") as f:
                    existing = json.load(f)
                break
            except Exception:
                pass

    data = {
        "account": acc,
        "cookie": cookie,
        "mtgsig": mtgsig or existing.get("mtgsig", ""),
        "update_time": time.strftime("%Y-%m-%d %H:%M:%S")
    }
    with open(cred_file, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

    if acc == "本部":
        os.makedirs(os.path.dirname(CREDENTIALS_FILE), exist_ok=True)
        with open(CREDENTIALS_FILE, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)


def load_credentials(account: str = None):
    """
    加载指定账号的凭证（默认加载「本部」，并兼容旧版根目录 auth/credentials.json）。
    """
    acc = normalize_account_name(account)
    cred_file, _ = get_account_paths(acc)
    candidates = [cred_file]
    if acc == "本部":
        candidates.append(CREDENTIALS_FILE)

    for fp in candidates:
        if os.path.exists(fp):
            try:
                with open(fp, "r", encoding="utf-8") as f:
                    creds = json.load(f)
                c, s = creds.get("cookie", ""), creds.get("mtgsig", "")
                if c and s:
                    return c, s
            except Exception:
                pass
    return None, None


if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser(description="美团经营宝凭证获取工具（支持多账号独立登录）")
    parser.add_argument("--account", "-a", default="本部", help="账号名称（如 本部、广分，默认 本部）")
    parser.add_argument("--force", "-f", action="store_true", help="强制重新登录（清除该账号已有登录态）")
    args = parser.parse_args()

    acc = normalize_account_name(args.account)
    _, target_auth_file = get_account_paths(acc)

    print("="*60)
    print(f"美团经营宝凭证获取工具 (当前账号: {acc})")
    print("="*60)

    if args.force:
        if os.path.exists(target_auth_file):
            print(f"[{acc}] 强制重新登录，删除旧登录态...")
            os.remove(target_auth_file)
        if acc == "本部" and os.path.exists(AUTH_STATE_FILE):
            os.remove(AUTH_STATE_FILE)

    cookie, mtgsig, need_relogin = fetch_credentials(account=acc)

    if need_relogin:
        print(f"\n[{acc}] 登录态过期，正在重新登录...")
        if os.path.exists(target_auth_file):
            os.remove(target_auth_file)
        if acc == "本部" and os.path.exists(AUTH_STATE_FILE):
            os.remove(AUTH_STATE_FILE)
        cookie, mtgsig, _ = fetch_credentials(account=acc)

    if cookie:
        print(f"\n[OK] [{acc}] Cookie 获取成功 (长度: {len(cookie)})")
        save_credentials(cookie, mtgsig, account=acc)

        print("\n" + "="*60)
        print(f"[{acc}] 凭证获取完成！")
        print("="*60)

        if mtgsig:
            print(f"[OK] mtgsig 获取成功 (长度: {len(mtgsig)})")
            print(f"mtgsig: {mtgsig[:80]}...")
        else:
            print("[WARNING] mtgsig 未捕获到，请手动刷新报表页面后重试")
    else:
        print(f"\n[ERROR] [{acc}] Cookie 获取失败，请重试！")
