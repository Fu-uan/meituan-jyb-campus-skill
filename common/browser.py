# -*- coding: utf-8 -*-
"""
跨平台（Windows / macOS / Linux）浏览器与 Playwright Node 驱动自适应启动模块。

解决跨电脑推广时的三类环境差异：
1. 自动探测并补齐 Playwright 缺失的 Node 驱动（兼容 Windows node.exe 与 macOS/Linux node，
   动态通配 WorkBuddy 各版本内置 Node 及系统 PATH / Homebrew / 官方安装目录，不写死版本号）。
2. 按操作系统自动优先复用同事电脑已安装的现成 Chromium 系浏览器（免下载内核，且 auth.json 登录态完全互通）：
   - 可选环境变量覆盖：JYB_BROWSER=chrome / msedge / chromium 或浏览器可执行文件绝对路径；
   - macOS 默认优先级：Google Chrome -> Microsoft Edge -> Brave / Arc / 系统 Chromium -> Playwright 内置 Chromium；
   - Windows 默认优先级：Google Chrome -> Microsoft Edge -> 本地路径探测 -> Playwright 内置 Chromium；
   - 若本机无现成 Chrome/Edge 且 Playwright 内置 Chromium 尚未下载，自动静默执行一次安装后启动。
3. 兼容 macOS 与 Windows 的大窗口启动参数，避免经营宝登录框在窄窗口右侧被裁切。
"""

import glob
import os
import shutil
import subprocess
import sys
from typing import List, Optional, Tuple


def ensure_playwright_node() -> Optional[str]:
    """确保 Playwright Python 驱动层能找到可用的 Node 可执行文件（跨 Windows / macOS / Linux）。"""
    existing = os.environ.get("PLAYWRIGHT_NODEJS_PATH")
    if existing and os.path.isfile(existing):
        return existing

    try:
        import playwright as _pw
    except ImportError as exc:
        raise RuntimeError("未安装 playwright，请先执行: pip install -r requirements.txt") from exc

    is_win = sys.platform == "win32"
    node_name = "node.exe" if is_win else "node"
    pw_driver_dir = os.path.join(os.path.dirname(_pw.__file__), "driver")
    bundled_candidates = [
        os.path.join(pw_driver_dir, node_name),
        os.path.join(pw_driver_dir, "node", "bin", node_name),
    ]
    for fp in bundled_candidates:
        if os.path.isfile(fp):
            return fp

    # Playwright 驱动目录缺少自带 node 时，按跨平台顺序自动探测外部 Node 18+
    candidates: List[str] = []
    home = os.path.expanduser("~")

    # 1) WorkBuddy 内置各版本 Node（动态通配版本号，按版本倒序取最新）
    wb_patterns = [
        os.path.join(home, ".workbuddy", "binaries", "node", "versions", "*", node_name),
        os.path.join(home, ".workbuddy", "binaries", "node", "versions", "*", "bin", node_name),
    ]
    for pat in wb_patterns:
        matched = sorted(glob.glob(pat), reverse=True)
        candidates.extend(matched)

    # 2) 系统 PATH 中的 node（涵盖 nvm / fnm / volta / 官方安装包）
    which_node = shutil.which("node")
    if which_node:
        candidates.append(which_node)

    # 3) 各操作系统常见固定安装位置兜底（GUI 启动进程有时未继承完整 shell PATH）
    if is_win:
        for env_key in ("ProgramFiles", "ProgramFiles(x86)", "LOCALAPPDATA"):
            base = os.environ.get(env_key)
            if base:
                candidates.append(os.path.join(base, "nodejs", "node.exe"))
                candidates.append(os.path.join(base, "Programs", "nodejs", "node.exe"))
    else:
        candidates.extend([
            "/opt/homebrew/bin/node",
            "/usr/local/bin/node",
            "/usr/bin/node",
        ])
        nvm_matched = sorted(
            glob.glob(os.path.join(home, ".nvm", "versions", "node", "*", "bin", "node")),
            reverse=True,
        )
        candidates.extend(nvm_matched)

    for cand in candidates:
        if cand and os.path.isfile(cand):
            os.environ["PLAYWRIGHT_NODEJS_PATH"] = cand
            return cand

    return None


def _default_window_args(headless: bool, maximize: bool) -> List[str]:
    if headless or not maximize:
        return []
    if sys.platform == "darwin":
        # macOS 下单纯传 --start-maximized 可能保持默认窄窗口，补足最小宽屏尺寸防止右侧登录框被裁切
        return ["--start-maximized", "--window-size=1440,900"]
    return ["--start-maximized"]


def _extra_executable_candidates() -> List[Tuple[str, str]]:
    """当 Playwright 标准 channel 名称未命中时，补充探测本机已安装的 Chromium 内核浏览器路径。"""
    items: List[Tuple[str, str]] = []
    if sys.platform == "darwin":
        items.extend([
            ("Google Chrome", "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"),
            ("Microsoft Edge", "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge"),
            ("Chromium", "/Applications/Chromium.app/Contents/MacOS/Chromium"),
            ("Brave Browser", "/Applications/Brave Browser.app/Contents/MacOS/Brave Browser"),
            ("Arc", "/Applications/Arc.app/Contents/MacOS/Arc"),
        ])
    elif sys.platform == "win32":
        roots = [
            os.environ.get("LOCALAPPDATA", ""),
            os.environ.get("ProgramFiles", ""),
            os.environ.get("ProgramFiles(x86)", ""),
        ]
        for r in roots:
            if not r:
                continue
            items.extend([
                ("Google Chrome", os.path.join(r, "Google", "Chrome", "Application", "chrome.exe")),
                ("Microsoft Edge", os.path.join(r, "Microsoft", "Edge", "Application", "msedge.exe")),
                ("Chromium", os.path.join(r, "Chromium", "Application", "chrome.exe")),
                ("Brave Browser", os.path.join(r, "BraveSoftware", "Brave-Browser", "Application", "brave.exe")),
            ])
    else:
        for cmd, label in (
            ("google-chrome", "Google Chrome"),
            ("google-chrome-stable", "Google Chrome"),
            ("microsoft-edge", "Microsoft Edge"),
            ("chromium", "Chromium"),
            ("chromium-browser", "Chromium"),
        ):
            fp = shutil.which(cmd)
            if fp:
                items.append((label, fp))
    return items


def launch_browser(playwright_instance, headless: bool = False, maximize: bool = True, verbose: bool = True):
    """
    按系统自动优先复用同事电脑现成浏览器，未命中时回退 Playwright 内置 Chromium（缺失时自动静默安装一次）。
    """
    args = _default_window_args(headless=headless, maximize=maximize)
    override = (os.environ.get("JYB_BROWSER") or "").strip()

    # 1) 用户显式指定 JYB_BROWSER（支持可执行文件路径、chrome、msedge、chromium）
    if override:
        if os.path.isfile(override):
            browser = playwright_instance.chromium.launch(
                executable_path=override, headless=headless, args=args
            )
            if verbose:
                print(f"使用指定浏览器: {override}")
            return browser
        if override.lower() != "chromium":
            browser = playwright_instance.chromium.launch(
                channel=override, headless=headless, args=args
            )
            if verbose:
                print(f"使用指定浏览器通道: {override}")
            return browser

    # 2) 自动优先复用本机已安装的现成浏览器（macOS 与 Windows 均支持 Chrome / Edge 免下载直接启动）
    if override.lower() != "chromium":
        # macOS 优先 Chrome -> Edge；Windows 优先 Chrome -> Edge（未装 Chrome 时毫秒级自动切到系统自带 Edge）
        channel_order = [
            ("chrome", "Google Chrome"),
            ("msedge", "Microsoft Edge"),
        ]
        for ch, label in channel_order:
            try:
                browser = playwright_instance.chromium.launch(
                    channel=ch, headless=headless, args=args
                )
                if verbose:
                    print(f"使用本机浏览器: {label}")
                return browser
            except Exception:
                continue

        # 补充探测非标准注册但实际存在的 Chromium 系浏览器路径
        seen_paths = set()
        for label, exe_path in _extra_executable_candidates():
            if not exe_path or exe_path in seen_paths or not os.path.isfile(exe_path):
                continue
            seen_paths.add(exe_path)
            try:
                browser = playwright_instance.chromium.launch(
                    executable_path=exe_path, headless=headless, args=args
                )
                if verbose:
                    print(f"使用本机浏览器: {label} ({exe_path})")
                return browser
            except Exception:
                continue

    # 3) 回退到 Playwright 内置 Chromium；若首次尚未安装内核，自动拉取一次
    try:
        browser = playwright_instance.chromium.launch(headless=headless, args=args)
        if verbose:
            print("使用浏览器: Playwright 内置 Chromium")
        return browser
    except Exception as first_err:
        err_msg = str(first_err)
        if "Executable doesn't exist" in err_msg or "playwright install" in err_msg.lower():
            if verbose:
                print("未检测到本机 Chrome/Edge，正在首次自动配置内置 Chromium 浏览器内核...")
            subprocess.run(
                [sys.executable, "-m", "playwright", "install", "chromium"],
                check=True,
            )
            browser = playwright_instance.chromium.launch(headless=headless, args=args)
            if verbose:
                print("使用浏览器: Playwright 内置 Chromium（已完成首次自动配置）")
            return browser
        raise
