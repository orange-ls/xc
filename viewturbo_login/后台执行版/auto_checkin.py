#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ViewTurbo 自动签到脚本

功能流程：
1. 启动 Chromium 浏览器，打开 https://viewturbo.net/zh/my
2. 判断登录状态；若未登录则读取 config.json 中的账号密码自动登录
3. 自动点击签到按钮并判断签到是否成功
   - 失败则刷新页面后重新点击签到
   - 共尝试 retry_times 次（默认 3 次），仍失败则提示失败

依赖：
    pip install -r requirements.txt
    python -m playwright install chromium
"""

from __future__ import annotations

import json
import logging
import os
import sys
import time
from pathlib import Path
from urllib.parse import unquote, urlparse

try:
    from playwright.sync_api import (
        Error as PlaywrightError,
        TimeoutError as PlaywrightTimeoutError,
        sync_playwright,
    )
except ImportError:  # pragma: no cover
    print("缺少依赖 playwright，请先执行：")
    print("  pip install playwright")
    print("  python -m playwright install chromium")
    sys.exit(2)

if getattr(sys, "frozen", False):
    # PyInstaller 打包成 exe 后，配置文件等放在 exe 所在目录
    BASE_DIR = Path(sys.executable).resolve().parent
else:
    BASE_DIR = Path(__file__).resolve().parent
CONFIG_PATH = BASE_DIR / "config.json"
STATE_PATH = BASE_DIR / "storage_state.json"  # 登录状态缓存（可加速下次运行）
LOG_PATH = BASE_DIR / "run.log"
SCREENSHOT_DIR = BASE_DIR / "screenshots"

logger = logging.getLogger("viewturbo_checkin")


# --------------------------------------------------------------------------
# 基础工具
# --------------------------------------------------------------------------
def setup_logging() -> None:
    logger.setLevel(logging.INFO)
    logger.handlers.clear()
    fmt = logging.Formatter("%(asctime)s [%(levelname)s] %(message)s", "%Y-%m-%d %H:%M:%S")
    sh = logging.StreamHandler(sys.stdout)
    sh.setFormatter(fmt)
    logger.addHandler(sh)
    fh = logging.FileHandler(LOG_PATH, encoding="utf-8")
    fh.setFormatter(fmt)
    logger.addHandler(fh)


def load_config() -> dict:
    if not CONFIG_PATH.exists():
        logger.error("找不到配置文件：%s", CONFIG_PATH)
        sys.exit(2)
    try:
        cfg = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
    except Exception as exc:
        logger.error("配置文件解析失败：%s", exc)
        sys.exit(2)

    email = (cfg.get("email") or "").strip()
    password = cfg.get("password") or ""
    if not email or not password:
        logger.error("请在 config.json 中填写 email 和 password 后再运行")
        sys.exit(2)
    return cfg


def _find_token(data):
    """从 Pinia 持久化的 user store 结构中递归查找 token 字段。"""
    if isinstance(data, dict):
        token = data.get("token")
        if isinstance(token, str) and token:
            return token
        for value in data.values():
            found = _find_token(value)
            if found:
                return found
    return ""


# --------------------------------------------------------------------------
# 签到机器人
# --------------------------------------------------------------------------
class ViewTurboCheckin:
    """ViewTurbo 自动登录 + 自动签到。"""

    # 签到入口按钮（个人中心页面）
    CHECKIN_BTN = "button.my-checkin-entry"
    # 登录页元素
    LOGIN_EMAIL = "input[type=email]"
    LOGIN_PASSWORD = "input[type=password]"
    LOGIN_SUBMIT = ".login-btn-primary .active-button"

    def __init__(self, cfg: dict):
        self.cfg = cfg
        self.my_url = cfg.get("my_url") or "https://viewturbo.net/zh/my"
        self.login_url = cfg.get("login_url") or "https://viewturbo.net/zh/login"
        self.email = (cfg.get("email") or "").strip()
        self.password = cfg.get("password") or ""
        self.retry_times = max(1, int(cfg.get("retry_times", 3)))
        self.timeout = int(cfg.get("timeout_ms", 30000))

    # ---------------- 浏览器上下文 ----------------
    def create_context(self, browser):
        kwargs = {"locale": "zh-CN"}
        if self.cfg.get("headless", False):
            # 无界面模式：使用默认视口
            kwargs["viewport"] = {"width": 1280, "height": 900}
        else:
            # 有界面模式：不固定视口，页面随最大化后的窗口自适应屏幕大小
            kwargs["no_viewport"] = True
        if self.cfg.get("save_login_state", True) and STATE_PATH.exists():
            kwargs["storage_state"] = str(STATE_PATH)
            logger.info("发现已保存的登录状态文件，将尝试复用：%s", STATE_PATH)
        try:
            return browser.new_context(**kwargs)
        except Exception as exc:
            logger.warning("复用登录状态失败（%s），改用全新会话", exc)
            kwargs.pop("storage_state", None)
            return browser.new_context(**kwargs)

    def save_state(self, ctx) -> None:
        if not self.cfg.get("save_login_state", True):
            return
        try:
            ctx.storage_state(path=str(STATE_PATH))
            logger.info("登录状态已保存：%s", STATE_PATH)
        except Exception as exc:
            logger.warning("保存登录状态失败：%s", exc)

    def screenshot(self, page, name: str) -> None:
        try:
            SCREENSHOT_DIR.mkdir(parents=True, exist_ok=True)
            path = SCREENSHOT_DIR / f"{name}_{time.strftime('%Y%m%d_%H%M%S')}.png"
            page.screenshot(path=str(path))
            logger.info("已保存截图：%s", path)
        except Exception as exc:
            logger.warning("截图失败：%s", exc)

    # ---------------- 页面访问与登录判断 ----------------
    def goto_my(self, page) -> None:
        """打开个人中心。未登录时站点会自动跳回首页。"""
        try:
            page.goto(self.my_url, wait_until="domcontentloaded", timeout=self.timeout)
        except PlaywrightTimeoutError:
            logger.warning("打开个人中心页面超时，继续等待页面加载")
            try:
                page.wait_for_load_state("domcontentloaded", timeout=self.timeout)
            except PlaywrightTimeoutError:
                pass
        except PlaywrightError as exc:
            logger.warning("打开个人中心页面异常，继续等待页面加载：%s", str(exc).splitlines()[0])
        try:
            page.wait_for_load_state("networkidle", timeout=15000)
        except PlaywrightTimeoutError:
            pass
        page.wait_for_timeout(1000)

    def _get_token(self, page) -> str:
        """读取 localStorage['user']（Pinia 持久化的用户 store）中的 token。"""
        try:
            raw = page.evaluate("() => localStorage.getItem('user')")
        except PlaywrightError:
            return ""
        if not raw:
            return ""
        try:
            return _find_token(json.loads(raw))
        except Exception:
            return ""

    def is_logged_in(self, page) -> bool:
        """当前页面是否处于已登录状态。"""
        page.wait_for_timeout(500)  # 给 SPA 的登录校验/跳转留时间
        if "/my" not in page.url:
            # 未登录访问 /zh/my 会被重定向到首页 /zh/
            return False
        token = self._get_token(page)
        if token:
            return True
        # 兜底：页面已渲染出登录账号链接（顶部 a[href="/zh/my"]，文本为数字账号）；
        # 未完成 hydration 的 SSR 静态占位不可信，不能作为已登录依据
        try:
            links = page.locator("a[href='/zh/my']")
            for i in range(links.count()):
                text = (links.nth(i).inner_text() or "").strip()
                if text and any(ch.isdigit() for ch in text):
                    return True
        except PlaywrightError:
            pass
        return False

    # ---------------- 自动登录 ----------------
    def login(self, page) -> bool:
        logger.info("开始自动登录，账号：%s", self.email)
        try:
            page.goto(self.login_url, wait_until="domcontentloaded", timeout=self.timeout)
            try:
                page.wait_for_load_state("networkidle", timeout=10000)
            except PlaywrightTimeoutError:
                pass
            page.wait_for_selector(self.LOGIN_EMAIL, state="visible", timeout=15000)
            page.fill(self.LOGIN_EMAIL, self.email)
            page.fill(self.LOGIN_PASSWORD, self.password)
        except PlaywrightTimeoutError:
            logger.error("登录页面加载失败：找不到邮箱/密码输入框")
            self.screenshot(page, "login_page_error")
            return False
        except PlaywrightError as exc:
            logger.error("打开登录页面异常：%s", str(exc).splitlines()[0])
            self.screenshot(page, "login_page_error")
            return False

        logger.info("账号密码填写完成，点击「登入」")
        resp_data = {}
        try:
            with page.expect_response(
                lambda r: "/appuser/reglogin" in r.url, timeout=20000
            ) as resp_info:
                page.locator(self.LOGIN_SUBMIT).first.click(timeout=10000)
            resp = resp_info.value
            try:
                resp_data = resp.json()
            except Exception:
                resp_data = {}
            logger.info("登录接口响应：HTTP %s, code=%s", resp.status, resp_data.get("code"))
        except PlaywrightTimeoutError:
            toast = self._read_toast(page)
            logger.error("登录请求超时/未收到响应%s", f"：{toast}" if toast else "")
            return False
        except PlaywrightError as exc:
            logger.error("登录操作异常：%s", exc)
            return False

        code = resp_data.get("code")
        if code is not None and code != 0:
            msg = (
                resp_data.get("msg")
                or resp_data.get("message")
                or self._read_toast(page)
                or "账号或密码错误"
            )
            logger.error("登录失败（code=%s）：%s", code, msg)
            return False

        # 登录成功后页面会离开 /login（默认跳转到 /zh/download）
        try:
            page.wait_for_url(lambda u: "/login" not in u, timeout=15000)
        except PlaywrightTimeoutError:
            toast = self._read_toast(page)
            if toast:
                logger.error("登录失败：%s", toast)
            else:
                logger.error("登录后页面未跳转，可能需要人工处理（如二次验证/初始化设置）")
                self.screenshot(page, "login_stuck")
            return False

        logger.info("登录成功，已跳转到：%s", page.url)
        page.wait_for_timeout(800)
        return True

    # ---------------- 签到相关读取 ----------------
    def _visible_checkin_button(self, page):
        """返回可见的签到按钮 locator；找不到返回 None。"""
        try:
            loc = page.locator(self.CHECKIN_BTN)
            count = loc.count()
        except PlaywrightError:
            return None
        for i in range(count):
            el = loc.nth(i)
            try:
                if el.is_visible():
                    return el
            except PlaywrightError:
                continue
        return None

    def _wait_checkin_button(self, page, timeout_ms: int | None = None) -> bool:
        try:
            page.wait_for_selector(
                self.CHECKIN_BTN, state="visible", timeout=timeout_ms or self.timeout
            )
            return True
        except PlaywrightTimeoutError:
            return False

    def _read_checkin_state(self, page) -> dict:
        """读取签到按钮当前状态。

        已签到特征（来自站点页面）：
          - 按钮带 is-checked 类
          - 按钮文案含「已领 / 已签到 / 今日已」
          - 按钮为 disabled 状态
        """
        btn = self._visible_checkin_button(page)
        if btn is None:
            return {"found": False, "text": "", "checked": False, "loading": False, "disabled": False}
        try:
            text = " ".join((btn.inner_text() or "").split())
        except PlaywrightError:
            text = ""
        try:
            cls = btn.get_attribute("class") or ""
        except PlaywrightError:
            cls = ""
        try:
            disabled = btn.is_disabled() or (btn.get_attribute("disabled") is not None)
        except PlaywrightError:
            disabled = False
        loading = "is-loading" in cls
        checked = (
            "is-checked" in cls
            or "已领" in text
            or "已签到" in text
            or "已领取" in text
            or "今日已" in text
        )
        return {
            "found": True,
            "text": text,
            "checked": checked,
            "loading": loading,
            "disabled": disabled,
        }

    def _read_toast(self, page) -> str:
        """读取页面上的 toast / 提示文案。"""
        try:
            loc = page.locator("[class*=toast]")
            for i in range(min(loc.count(), 10)):
                el = loc.nth(i)
                try:
                    if el.is_visible():
                        text = " ".join((el.inner_text() or "").split())
                        if text:
                            return text
                except PlaywrightError:
                    continue
        except PlaywrightError:
            pass
        return ""

    # ---------------- 签到流程 ----------------
    def _wait_user_rendered(self, page, timeout_ms: int = 90000) -> bool:
        """等待已登录用户数据渲染完成（前端 hydration 完成）。

        页面未渲染完成时只有 SSR 静态占位按钮（文案「签到挚会员」），
        此时点击无效、状态也不可信。已登录渲染完成的标志：
        顶部导航出现指向 /zh/my 的账号链接（文本为数字账号）。
        """
        deadline = time.time() + timeout_ms / 1000.0
        while time.time() < deadline:
            try:
                links = page.locator("a[href='/zh/my']")
                for i in range(links.count()):
                    text = (links.nth(i).inner_text() or "").strip()
                    if text and any(ch.isdigit() for ch in text):
                        return True
            except PlaywrightError:
                pass
            page.wait_for_timeout(500)
        return False

    def do_checkin(self, page) -> bool:
        if self._wait_user_rendered(page, 90000):
            logger.info("页面用户数据已加载完成")
        else:
            logger.warning("页面数据尚未渲染完成（可能网络较慢），刷新页面后重试等待")
            self._reload(page)
            if not self._wait_user_rendered(page, 90000):
                logger.error("页面长时间未加载完成，无法确认登录与签到状态，请稍后重试")
                return False

        if not self._wait_checkin_button(page):
            logger.error("页面上找不到签到按钮，可能登录状态异常")
            return False

        state = self._read_checkin_state(page)
        logger.info(
            "当前签到按钮状态：'%s'%s",
            state["text"],
            "（已签到）" if state["checked"] else "（未签到）",
        )
        if state["checked"]:
            logger.info("今日已签到，无需重复签到")
            return True

        for attempt in range(1, self.retry_times + 1):
            logger.info("----- 第 %d/%d 次签到尝试 -----", attempt, self.retry_times)
            if self._try_once(page):
                state = self._read_checkin_state(page)
                logger.info("签到成功，按钮状态：'%s'", state["text"])
                return True

            logger.warning("第 %d 次签到失败", attempt)
            if attempt >= self.retry_times:
                break

            logger.info("刷新页面后再次尝试签到…")
            self._reload(page)
            if not self._wait_checkin_button(page):
                logger.warning("刷新后未找到签到按钮")
                continue
            state = self._read_checkin_state(page)
            if state["checked"]:
                logger.info("刷新后发现今日已签到，判定签到成功")
                return True

        logger.error("已尝试 %d 次签到，均未成功", self.retry_times)
        return False

    def _try_once(self, page) -> bool:
        """执行一次「点击签到 -> 判断结果」。"""
        state = self._read_checkin_state(page)
        if state["checked"]:
            return True

        btn = self._visible_checkin_button(page)
        if btn is None:
            logger.warning("未找到可见的签到按钮")
            return False

        try:
            with page.expect_response(
                lambda r: "/appuser/checkin" in r.url and r.request.method == "POST",
                timeout=15000,
            ) as resp_info:
                btn.click(timeout=10000)
        except PlaywrightTimeoutError:
            # 没等签到接口响应：可能没发起请求，或网络很慢（请求成功了但响应未及时到达），
            # 用页面状态兜底判断
            if self._check_success(page, 5000):
                return True
            toast = self._read_toast(page)
            if toast:
                logger.warning("页面提示：%s", toast)
            else:
                logger.warning("等待签到接口响应超时")
            return False
        except PlaywrightError as exc:
            logger.warning("点击签到按钮失败：%s", exc)
            return False

        resp = resp_info.value
        data = {}
        try:
            data = resp.json()
        except Exception:
            data = {}
        code = data.get("code")
        msg = data.get("msg") or data.get("message") or ""
        logger.info("签到接口响应：HTTP %s, code=%s, msg='%s'", resp.status, code, msg)

        if code == 0:
            # 接口成功：再等页面按钮状态更新（给 UI 一点渲染时间）
            if self._check_success(page, 6000):
                return True
            logger.info("接口返回成功（页面按钮未及时刷新，仍判定签到成功）")
            return True

        # 接口明确失败
        if msg:
            logger.warning("签到失败原因：%s", msg)
        toast = self._read_toast(page)
        if toast:
            logger.warning("页面提示：%s", toast)
        return False

    def _check_success(self, page, timeout_ms: int) -> bool:
        """轮询等待页面出现签到成功信号。"""
        deadline = time.time() + timeout_ms / 1000.0
        while time.time() < deadline:
            state = self._read_checkin_state(page)
            if state["checked"]:
                return True
            toast = self._read_toast(page)
            if toast and "成功" in toast:
                return True
            page.wait_for_timeout(300)
        return False

    def _reload(self, page) -> None:
        try:
            page.reload(wait_until="domcontentloaded", timeout=self.timeout)
        except PlaywrightTimeoutError:
            logger.warning("刷新页面超时")
        except PlaywrightError as exc:
            logger.warning("刷新页面异常：%s", str(exc).splitlines()[0])
        try:
            page.wait_for_load_state("networkidle", timeout=10000)
        except PlaywrightTimeoutError:
            pass
        page.wait_for_timeout(1200)


def _setup_browsers_path() -> None:
    """PyInstaller 打包后显式指定 Chromium 浏览器目录。

    playwright 在 frozen 模式下默认把 PLAYWRIGHT_BROWSERS_PATH 设为 "0"，
    会去 exe 的临时解压目录里找浏览器导致启动失败。
    这里优先使用 exe 同级的 ms-playwright 目录，其次使用系统用户目录下的 ms-playwright。
    """
    if not getattr(sys, "frozen", False):
        return
    if os.environ.get("PLAYWRIGHT_BROWSERS_PATH"):
        return
    candidates = [BASE_DIR / "ms-playwright"]
    local_app_data = os.environ.get("LOCALAPPDATA")
    if local_app_data:
        candidates.append(Path(local_app_data) / "ms-playwright")
    for candidate in candidates:
        try:
            if candidate.is_dir() and any(candidate.iterdir()):
                os.environ["PLAYWRIGHT_BROWSERS_PATH"] = str(candidate)
                logger.info("使用浏览器目录：%s", candidate)
                return
        except OSError:
            continue
    logger.warning("未找到可用的 ms-playwright 浏览器目录，请先执行：python -m playwright install chromium")


def _read_system_proxy() -> str:
    """读取 Windows 系统代理（注册表），未启用或无代理时返回空串。"""
    if sys.platform != "win32":
        return ""
    try:
        import winreg

        with winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            r"Software\Microsoft\Windows\CurrentVersion\Internet Settings",
        ) as key:
            try:
                enabled = winreg.QueryValueEx(key, "ProxyEnable")[0]
            except FileNotFoundError:
                return ""
            if not enabled:
                return ""
            try:
                server = winreg.QueryValueEx(key, "ProxyServer")[0]
            except FileNotFoundError:
                return ""
        server = str(server or "").strip()
        if "=" in server:
            # 形如 "http=host:port;https=host:port"
            parts = dict(p.split("=", 1) for p in server.split(";") if "=" in p)
            server = parts.get("https") or parts.get("http") or ""
        if not server:
            return ""
        return server if "://" in server else "http://" + server
    except Exception:
        return ""


def _resolve_proxy(cfg_proxy: str = "") -> str:
    """确定后台浏览器使用的代理，优先级：config.json 的 proxy > 环境变量 > Windows 系统代理。"""
    value = (cfg_proxy or "").strip()
    if value:
        return value if "://" in value else "http://" + value
    for key in ("HTTPS_PROXY", "https_proxy", "HTTP_PROXY", "http_proxy", "ALL_PROXY", "all_proxy"):
        env_value = (os.environ.get(key) or "").strip()
        if env_value:
            return env_value
    return _read_system_proxy()


def _to_playwright_proxy(proxy_url: str) -> dict:
    """把代理 URL 转为 Playwright launch(proxy=...) 需要的字典。"""
    url = proxy_url if "://" in proxy_url else "http://" + proxy_url
    parsed = urlparse(url)
    server = f"{parsed.scheme}://{parsed.hostname or ''}"
    if parsed.port:
        server += f":{parsed.port}"
    proxy_cfg = {"server": server}
    if parsed.username:
        proxy_cfg["username"] = unquote(parsed.username)
    if parsed.password:
        proxy_cfg["password"] = unquote(parsed.password)
    return proxy_cfg


# --------------------------------------------------------------------------
# 入口
# --------------------------------------------------------------------------
def main() -> int:
    setup_logging()
    _setup_browsers_path()
    cfg = load_config()
    logger.info("配置加载完成：%s（账号：%s）", CONFIG_PATH, (cfg.get("email") or "").strip())

    with sync_playwright() as p:
        headless = bool(cfg.get("headless", False))
        launch_args = []
        if not headless:
            # 有界面模式：浏览器窗口启动时最大化，配合 no_viewport 让页面自适应屏幕
            launch_args.append("--start-maximized")
        launch_kwargs = {
            "headless": headless,
            "slow_mo": int(cfg.get("slow_mo_ms", 0)),
            "args": launch_args,
        }
        # 显式探测代理并传给浏览器：本机的网络出口依赖环境变量里的本地代理，
        # 而有头 Chromium 只读系统代理设置（本机未开启）、chrome-headless-shell 更是都不读，
        # 不传代理会导致 ERR_NAME_NOT_RESOLVED / ERR_TIMED_OUT
        proxy_url = _resolve_proxy(cfg.get("proxy") or "")
        if proxy_url:
            launch_kwargs["proxy"] = _to_playwright_proxy(proxy_url)
            logger.info("使用代理：%s", launch_kwargs["proxy"]["server"])
        browser = p.chromium.launch(**launch_kwargs)
        bot = ViewTurboCheckin(cfg)
        ctx = bot.create_context(browser)
        page = ctx.new_page()
        page.set_default_timeout(bot.timeout)

        try:
            logger.info("打开个人中心：%s", bot.my_url)
            bot.goto_my(page)

            if bot.is_logged_in(page):
                logger.info("登录状态有效，跳过登录")
            else:
                logger.info("当前未登录，开始自动登录流程")
                if not bot.login(page):
                    logger.error("========== 结果：自动登录失败，程序结束 ==========")
                    return 1
                bot.goto_my(page)
                if not bot.is_logged_in(page):
                    logger.error("登录后无法进入个人中心页面，程序结束")
                    bot.screenshot(page, "my_page_error")
                    return 1

            ok = bot.do_checkin(page)
            bot.save_state(ctx)

            if ok:
                logger.info("========== 结果：签到成功 ==========")
                return 0

            bot.screenshot(page, "checkin_failed")
            logger.error(
                "========== 结果：签到失败（已重试 %d 次） ==========", bot.retry_times
            )
            return 1
        finally:
            try:
                ctx.close()
            except Exception:
                pass
            try:
                browser.close()
            except Exception:
                pass


if __name__ == "__main__":
    sys.exit(main())
