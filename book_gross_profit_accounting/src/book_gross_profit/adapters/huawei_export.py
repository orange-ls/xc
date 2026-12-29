"""华为订单全字段报表导出适配器：Playwright 持久化上下文、自动登录、分片导出与下载。

页面元素按需求文档截图中的可见文字定位；首次在真实站点以 preview 模式校对后再正式使用。
"""
from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime, timedelta
from pathlib import Path
import json
import re
import time
from typing import Any

from playwright.sync_api import BrowserContext, Page, Playwright, sync_playwright

from ..config import AppConfig

LOGIN_URL_PART = 'uniportal.huawei.com'
TIME_FMT = '%Y-%m-%d %H:%M:%S'
# 列表里的日期与时间之间是不间断空格（\xa0），不能只认普通空格
CREATED_RE = re.compile(r'(\d{4}-\d{2}-\d{2})[\s\u00a0]+(\d{2}:\d{2}:\d{2})')
# “我的导出”列表页（点成功提示里的链接所到页面；作为点击失败时的兑底地址）
MY_EXPORTS_URL = ('https://partner.huawei.com/eplus/#/cn/group/my-huawei-cn'
                  '?layout=%2Fmy-exported-files&exportType=New_Order_Shipping_Plan')
# EDM 文档下载页的按钮文字带空格（“下 载”），且隐藏了一枚同名按钮，需匹配去空白后的文字
DOWNLOAD_BUTTON_RE = re.compile(r'下\s*载')


class ExportError(Exception):
    pass


@dataclass
class ExportResult:
    status: str
    file: Path | None = None
    message: str = ''


def login_frame(page: Page):
    """返回处于登录页的 frame（含主页面与子 iframe）；未检测到返回 None。
    登录页可能整页跳转，也可能只渲染在报表 iframe 内（主页面 URL 仍为 partner 报表地址），
    所以必须逐 frame 查 URL 与密码框，不能只看主页面。"""
    for root in [page] + [f for f in page.frames if f is not page.main_frame]:
        try:
            if LOGIN_URL_PART in root.url:
                return root
            if root.locator('input[type="password"]').count() > 0:
                return root
        except Exception:  # noqa: BLE001
            continue
    return None


def is_login_page(page: Page) -> bool:
    return login_frame(page) is not None


def next_task_earliest(task_time: datetime, last_created: datetime | None) -> datetime:
    """本次导出任务行的最小创建时间：先回退 2 分钟容忍时钟偏差；
    同一轮连续分片时要严格晚于上一片任务的创建时间，否则会把上一片的导出当成当前任务。"""
    earliest = task_time - timedelta(minutes=2)
    if last_created is not None:
        earliest = max(earliest, last_created + timedelta(seconds=1))
    return earliest


class HuaweiExporter:
    def __init__(self, cfg: AppConfig, ctx: Any, download_dir: Path):
        self.cfg = cfg
        self.ctx = ctx
        self.download_dir = Path(download_dir)
        self.download_dir.mkdir(parents=True, exist_ok=True)
        self._pw: Playwright | None = None
        self.browser_context: BrowserContext | None = None
        self._step = 0
        # 只有 preview 模式或失败留证时才截屏，live 成功流程不落盘
        self._preview = False

    # ---------- 生命周期 ----------
    def open(self) -> None:
        profile = self.cfg.resolve_path('browser.profile_dir')
        if profile is None:
            raise ExportError('未配置 browser.profile_dir（浏览器用户数据目录）')
        profile.mkdir(parents=True, exist_ok=True)
        self._pw = sync_playwright().start()
        # 不固定 viewport，按实际屏幕最大化窗口，避免窗口尺寸超出/小于屏幕
        self.browser_context = self._pw.chromium.launch_persistent_context(
            user_data_dir=str(profile), channel=self.cfg.get('browser.channel', 'chrome') or 'chrome',
            headless=False, accept_downloads=True, downloads_path=str(self.download_dir),
            no_viewport=True, args=['--start-maximized'], locale='zh-CN')
        self.browser_context.set_default_timeout(30_000)
        self._downloads: list = []
        self._last_task_created: datetime | None = None
        self._last_file_name = ''
        for existing in self.browser_context.pages:
            existing.on('download', self._downloads.append)
        self.browser_context.on('page', lambda p: p.on('download', self._downloads.append))
        self._restore_state()

    # ---------- 登录状态复用 ----------
    def _state_file(self) -> Path:
        configured = self.cfg.resolve_path('browser.state_file')
        if configured:
            return configured
        profile = self.cfg.resolve_path('browser.profile_dir') or Path('.')
        return Path(str(profile) + '.state.json')

    def _restore_state(self) -> None:
        """把上次登录成功时保存的 Cookie（含会话级 Cookie）注入新开的浏览器，避免重复身份验证。"""
        state_file = self._state_file()
        if not state_file.is_file():
            return
        try:
            state = json.loads(state_file.read_text(encoding='utf-8'))
            cookies = [c for c in state.get('cookies', []) if any(d in c.get('domain', '') for d in ('huawei.com',))]
            if cookies:
                self.browser_context.add_cookies(cookies)
                self.ctx.log(f'已注入上次登录的会话 Cookie {len(cookies)} 条')
        except Exception as exc:  # noqa: BLE001
            self.ctx.log(f'读取登录状态失败，将重新登录: {exc}')

    def _save_state(self) -> None:
        try:
            state_file = self._state_file()
            state_file.parent.mkdir(parents=True, exist_ok=True)
            self.browser_context.storage_state(path=str(state_file))
            self.ctx.log(f'登录状态已保存到 {state_file}')
        except Exception as exc:  # noqa: BLE001
            self.ctx.log(f'保存登录状态失败: {exc}')

    def close(self) -> None:
        try:
            if self.browser_context is not None:
                self.browser_context.close()
        finally:
            if self._pw is not None:
                self._pw.stop()
                self._pw = None

    def __enter__(self) -> 'HuaweiExporter':
        self.open()
        return self

    def __exit__(self, *exc) -> None:
        self.close()

    # ---------- 工具 ----------
    def _shot(self, page: Page, name: str, force: bool = False) -> Path | None:
        if not (self._preview or force):
            return None
        self._step += 1
        path = self.ctx.root / f'{self._step:02d}-{name}.png'
        try:
            page.screenshot(path=str(path), full_page=True)
        except Exception:  # noqa: BLE001
            pass
        return path

    def _click(self, page: Page, name: str, timeout: float = 15_000, exact: bool = False) -> None:
        """优先按钮角色，其次可见文字，避免依赖 class 名。"""
        candidates = [page.get_by_role('button', name=name, exact=exact),
                      page.get_by_role('link', name=name, exact=exact),
                      page.get_by_role('menuitem', name=name, exact=exact),
                      page.get_by_text(name, exact=exact)]
        for locator in candidates:
            try:
                locator.first.click(timeout=timeout)
                return
            except Exception:  # noqa: BLE001
                continue
        raise ExportError(f'页面中未找到可点击的“{name}”')

    def _dialog_button(self, page: Page, name: str) -> None:
        for selector in ('.el-dialog', '.el-message-box', '[role="dialog"]', '.hwc-dialog'):
            dialog = page.locator(f'{selector}:visible')
            try:
                if dialog.count():
                    dialog.get_by_role('button', name=name).first.click(timeout=5_000)
                    return
            except Exception:  # noqa: BLE001
                continue
        self._click(page, name, timeout=5_000, exact=True)

    # ---------- 报表页：查询表单位于 iframe 中 ----------
    FRAME_SELECTOR = 'iframe.iframe-page__frame'
    DIALOG_SELECTORS = ('.el-dialog', '.el-message-box', '[role="dialog"]', '.hwc-dialog')
    # 报表页日期表单项在 Vue 表单模型中的字段名
    DATE_MODEL_PROPS = {'订单激活开始日期': 'activatedDateStart', '订单激活结束日期': 'activatedDateEnd'}

    def _report_frame(self, page: Page):
        return page.frame_locator(self.FRAME_SELECTOR)

    def _roots(self, page: Page) -> list:
        """主页面与所有子 frame，按顺序尝试定位。"""
        return [page] + [f for f in page.frames if f is not page.main_frame]

    def _wait_report_form(self, page: Page, timeout: float = 60_000) -> str:
        """等待报表查询表单渲染出来，返回 ready / login / timeout。
        不等 networkidle（页面有长连接，每次都会白等满超时）；
        轮询时一旦发现被重定向到登录页立即返回 login，避免会话失效时在登录页白等满 60 秒。"""
        deadline = datetime.now().timestamp() + timeout / 1000
        frame = self._report_frame(page)
        while True:
            try:
                if is_login_page(page):
                    return 'login'
            except Exception:  # noqa: BLE001
                pass
            try:
                if frame.get_by_text('订单激活开始日期', exact=False).first.count():
                    page.wait_for_timeout(600)
                    return 'ready'
            except Exception:  # noqa: BLE001
                pass
            if datetime.now().timestamp() >= deadline:
                return 'timeout'
            page.wait_for_timeout(500)

    def _dump_page(self, page: Page) -> None:
        """导出报表页文本与结构（含 iframe），用于校对定位。"""
        texts, htmls = [], []
        for root in self._roots(page):
            try:
                texts.append(f'--- frame {root.url}\n' + root.inner_text('body'))
                htmls.append(f'<!-- frame {root.url} -->\n' + root.content())
            except Exception:  # noqa: BLE001
                continue
        (self.ctx.root / 'report-page.txt').write_text('\n'.join(texts), encoding='utf-8')
        (self.ctx.root / 'report-page.html').write_text('\n'.join(htmls), encoding='utf-8')

    def _close_picker(self, page: Page) -> None:
        """点空白处收起日期面板（不能按 Esc：Esc 会把已输入的值清空）。"""
        try:
            page.mouse.click(900, 650)
            page.wait_for_timeout(300)
        except Exception:  # noqa: BLE001
            pass

    def _fill_date(self, root, page: Page, label: str, value: datetime) -> None:
        """日期控件只能点选日期（输入框按 12 小时制显示，键盘输入的时分秒会被改写），
        直接写 Vue 表单模型的字符串，查询区间才能精确为 00:00:00 ~ 23:59:59。"""
        expected = value.strftime(TIME_FMT)
        text_label = root.get_by_text(label, exact=False).first
        field = text_label.locator('xpath=ancestor::*[.//input][1]').locator('input').first
        prop = self.DATE_MODEL_PROPS.get(label)
        if prop:
            ok = field.evaluate("""(e, [prop, text]) => {
                const ed = e.closest('.aui-date-editor');
                let cur = ed && ed.__vue__;
                for (let i = 0; i < 16 && cur; i++) {
                    if (cur.$options && cur.$options.name === 'AuiForm') {
                        const model = (cur._props || {}).model;
                        if (!model) return false;
                        model[prop] = text;
                        return model[prop] === text;
                    }
                    cur = cur.$parent;
                }
                return false;
            }""", [prop, expected])
            if ok:
                page.wait_for_timeout(300)
                # 控件按 12 小时制显示（hh），模型值正确但输入框会显示 12:00:00/11:59:59；
                # 仅改输入框显示文本，模型值与导出请求仍为 24 小时制精确值
                field.evaluate("(e, text) => { e.value = text; }", expected)
                self.ctx.log(f'{label} 设为: {expected}（输入框显示 {field.input_value(timeout=3_000)}）')
                return
            self.ctx.log(f'{label} 未找到表单模型，改为键盘输入')
        # 回退：页面组件改版导致找不到表单模型时，仍用键盘输入（只校验日期部分）
        for attempt in range(3):
            field.click()
            page.keyboard.press('Control+A')
            page.keyboard.type(expected)
            page.keyboard.press('Enter')
            page.wait_for_timeout(500)
            try:
                current = field.input_value(timeout=3_000)
            except Exception:  # noqa: BLE001
                current = None
            if current and current.startswith(expected[:10]):
                self.ctx.log(f'{label} 当前值: {current}')
                return
            self.ctx.log(f'{label} 第 {attempt + 1} 次输入后为 {current}，与日期 {expected[:10]} 不一致，重试')
        try:
            self.ctx.log(f'{label} 输入框最终值: {field.input_value(timeout=3_000)}（期望日期 {expected[:10]}）')
        except Exception:  # noqa: BLE001
            pass

    def _click_any(self, page: Page, name: str, exact: bool = False, timeout: float = 8_000):
        """先在主页与各 iframe 快速判断存在性再点；直接 click 会对每个不匹配的 root 白等满 timeout。"""
        deadline = datetime.now().timestamp() + timeout / 1000
        while True:
            for root in self._roots(page):
                for locator in (root.get_by_role('button', name=name, exact=exact),
                                root.get_by_role('link', name=name, exact=exact),
                                root.get_by_role('menuitem', name=name, exact=exact),
                                root.get_by_text(name, exact=exact)):
                    try:
                        target = locator.first
                        if target.count() and target.is_visible():
                            target.click(timeout=5_000)
                            return root
                    except Exception:  # noqa: BLE001
                        continue
            if datetime.now().timestamp() >= deadline:
                break
            page.wait_for_timeout(300)
        raise ExportError(f'页面中未找到可点击的“{name}”')

    def _page_text(self, page: Page) -> str:
        try:
            return page.inner_text('body')
        except Exception:  # noqa: BLE001
            return ''

    # ---------- 登录 ----------
    def _settle(self, page: Page, seconds: float = 3_000) -> None:
        """只等 DOM 就绪与短暂缓冲；不等 networkidle（页面有长连接，每次会白等满超时）。"""
        try:
            page.wait_for_load_state('domcontentloaded', timeout=seconds)
        except Exception:  # noqa: BLE001
            pass
        page.wait_for_timeout(800)

    def ensure_logged_in(self, page: Page) -> None:
        wait = float(self.cfg.get('login.wait_seconds', 600))
        self._settle(page)
        if not is_login_page(page):
            self.ctx.log('华为站点登录状态正常')
            return
        account = self.cfg.get('huawei.account')
        password = self.cfg.get('huawei.password')
        if not account or not password or str(account).startswith('<'):
            if not self._wait_manual_login(page, '检测到华为登录页，请在浏览器中手动登录后继续', wait):
                raise ExportError('等待人工登录超时')
            return
        try:
            # Uniportal 登录表单（Element UI）：#username / #password / #login-btn，表单可能在 iframe 内
            frame = login_frame(page) or page
            user = frame.locator('#username, input[autocomplete="username"], input[type="text"]:visible').first
            user.fill(str(account))
            frame.locator('#password, input[type="password"]').first.fill(str(password))
            frame.locator('#login-btn').first.click(timeout=10_000)
        except Exception as exc:  # noqa: BLE001
            self._shot(page, 'login-failed', force=True)
            raise ExportError(f'自动填写登录表单失败: {exc}') from exc
        # 出现验证码或二次验证时交给人工；登录成功后页面自动跳转并稳定，程序检测到即继续
        if not self._wait_manual_login(page, '登录需要验证码或二次验证，请在浏览器中完成后继续', wait):
            self._shot(page, 'login-timeout', force=True)
            raise ExportError('等待人工完成登录超时')
        self.ctx.log('华为站点登录成功')

    def _wait_manual_login(self, page: Page, message: str, wait: float) -> bool:
        self.ctx.emit('needs_user', message=message, timeout_seconds=wait)
        self.ctx.logger.warning(f'等待人工操作: {message}')
        deadline = datetime.now().timestamp() + wait
        stable = 0
        while datetime.now().timestamp() < deadline:
            # 提交后页面会短暂离开登录页再跳回，需连续 3 次（约 1.5 秒）不在登录页才算成功
            stable = stable + 1 if not is_login_page(page) else 0
            if stable >= 3:
                return True
            if self.ctx.poll_continue(2):
                return True
            page.wait_for_timeout(500)
        return False

    def _ensure_report_ready(self, page: Page, url: str, login_rounds: int = 2) -> str:
        """确认已登录且报表查询表单已渲染，返回 ready / login / timeout。
        报表页是 SPA：会话 Cookie 过期时先正常打开 partner 壳页，随后才被前端跳到 Uniportal 登录页，
        所以不能只看打开瞬间的 URL 是否登录页，必须边等表单边监视重定向，发现登录页就走登录流程再回来。"""
        for _ in range(login_rounds + 1):
            state = 'login' if is_login_page(page) else self._wait_report_form(page)
            if state != 'login':
                return state
            self.ctx.log('华为站点跳转到登录页，会话已失效，开始登录')
            self.ensure_logged_in(page)
            # 登录后可能停在伙伴工作台首页而非报表页，需重新打开报表页
            if 'order-full-field-report' not in page.url:
                page.goto(url, wait_until='domcontentloaded')
                self._settle(page)
        return 'login'

    # ---------- 导出 ----------
    def export_segment(self, page: Page, start: datetime, end: datetime, preview: bool) -> ExportResult:
        self._preview = preview
        url = self.cfg.get('huawei.order_report_url')
        if not url:
            raise ExportError('未配置 huawei.order_report_url')
        page.goto(url, wait_until='domcontentloaded')
        self._settle(page)
        state = self._ensure_report_ready(page, url)
        self.ctx.log(f'当前页面: {page.url}')
        ready = state == 'ready'
        if ready:
            # 表单渲染出来才证明会话真正有效，此时保存登录状态，避免把失效 Cookie 当有效状态写回
            self._save_state()
        if preview or not ready:
            # preview 留校对图；live 只在表单没渲染出来（异常）时留图
            self._shot(page, 'report-page', force=True)
            self._dump_page(page)
        if preview:
            return ExportResult(status='success', message='preview：已打开报表页并截图，未提交导出')
        if not ready:
            if state == 'login':
                raise ExportError(f'华为站点登录未完成，当前仍停留在登录页 {page.url}')
            raise ExportError(f'报表页 {page.url} 未在预期时间内渲染出查询表单，请查看截图')
        # 上一片导出任务成功后残留的“提示信息”弹窗会遮住表单，不关掉无法点日期输入框
        self._dismiss_dialogs(page)
        frame = self._report_frame(page)
        self._fill_date(frame, page, '订单激活开始日期', start)
        self._fill_date(frame, page, '订单激活结束日期', end)
        self._shot(page, 'dates-filled')
        task_time = datetime.now()
        self._click_any(page, '导出', exact=True)
        page.wait_for_timeout(1_000)
        self._shot(page, 'export-dialog')
        self._dialog_confirm(page)
        page.wait_for_timeout(1_500)
        self._shot(page, 'export-submitted')
        if self._empty_notice_visible(page):
            self._dismiss_dialogs(page)
            return ExportResult(status='no_data', message='页面提示“没有符合条件的数据”')
        exports_page = self._open_exports(page)
        try:
            return self._poll_and_download(exports_page, task_time, start, end)
        finally:
            # 关掉“我的导出”页签并把报表页切回前台，否则界面停在“我的导出”，看起来像卡住
            if exports_page is not page:
                try:
                    if not exports_page.is_closed():
                        exports_page.close()
                except Exception:  # noqa: BLE001
                    pass
            try:
                page.bring_to_front()
            except Exception:  # noqa: BLE001
                pass
            self.ctx.log('已关闭“我的导出”页签并切回报表页')

    def _empty_notice_visible(self, page: Page) -> bool:
        """点确认后页面可能弹“没有符合条件的数据”，此时无需再去“我的导出”等任务。"""
        for root in self._roots(page):
            try:
                if root.get_by_text('没有符合条件的数据').count():
                    return True
            except Exception:  # noqa: BLE001
                continue
        return False

    def _dismiss_dialogs(self, page: Page) -> None:
        """关掉报表页残留的提示弹窗（如导出成功后的“提示信息”），否则遮罩会挡住下一次查询。"""
        for root in self._roots(page):
            for selector in self.DIALOG_SELECTORS:
                try:
                    dialog = root.locator(f'{selector}:visible')
                    if not dialog.count():
                        continue
                    button = dialog.get_by_role('button', name='确定').first
                    if button.count():
                        button.click(timeout=3_000)
                except Exception:  # noqa: BLE001
                    continue
            # 提示框可能不是上述框架的弹窗类名，报表页表单里没有“确定”按钮，直接点它即可
            try:
                button = root.get_by_role('button', name='确定', exact=True).first
                if button.count() and button.is_visible():
                    button.click(timeout=3_000)
            except Exception:  # noqa: BLE001
                continue

    CONFIRM_BUTTON_RE = re.compile(r'确\s*[定认]')

    def _dialog_confirm(self, page: Page, timeout: float = 6_000) -> None:
        """点击弹窗中的确认按钮（实际文案为“确定”）。先判断可见按钮存在再点，
        避免在原实现里对没有该按钮的 iframe 逐个等满 click 超时（白等 9 秒）。"""
        deadline = datetime.now().timestamp() + timeout / 1000
        while datetime.now().timestamp() < deadline:
            for root in self._roots(page):
                try:
                    buttons = root.locator('button:visible, [role="button"]:visible').filter(
                        has_text=self.CONFIRM_BUTTON_RE)
                    if buttons.count():
                        buttons.first.click(timeout=3_000)
                        return
                except Exception:  # noqa: BLE001
                    continue
            page.wait_for_timeout(300)
        raise ExportError('未找到导出确认按钮')

    def _open_exports(self, page: Page) -> Page:
        """等导出成功提示出现，优先模拟点击其中的“请到我的华为->我的导出。”链接；
        点击未跳转时用固定的“我的导出”页地址打开新页签（同页签跳转也能识别）。"""
        deadline = datetime.now().timestamp() + 30
        while datetime.now().timestamp() < deadline:
            for root in self._roots(page):
                try:
                    # 报表 iframe 里有一枚隐藏的模板链接也含“我的导出”，必须只取可见的那枚，
                    # 否则 Playwright 会为等隐藏元素可见而超时（人工点的是弹窗里可见的那个）
                    links = root.locator('a:visible', has_text='我的导出')
                    if links.count() == 0:
                        continue
                    link = links.first
                    href = link.get_attribute('href') or ''
                    self.ctx.log(f'我的导出链接: {href}')
                    try:
                        with page.context.expect_page(timeout=6_000) as popup_info:
                            link.click(timeout=2_000)
                        popup = popup_info.value
                        popup.wait_for_load_state('domcontentloaded')
                        popup.wait_for_timeout(1_500)
                        self.ctx.log(f'我的导出页面: {popup.url}')
                        self._dismiss_dialogs(page)
                        return popup
                    except Exception as exc:  # noqa: BLE001
                        self.ctx.log(f'点击“我的导出”链接未新开页签: {str(exc).splitlines()[0]}')
                    page.wait_for_timeout(500)
                    if 'my-exported-files' in page.url or 'my-huawei' in page.url:
                        self.ctx.log(f'我的导出页面（同页签）: {page.url}')
                        return page
                    new_page = page.context.new_page()
                    try:
                        new_page.goto(MY_EXPORTS_URL, wait_until='domcontentloaded', timeout=60_000)
                        new_page.wait_for_timeout(1_000)
                        self.ctx.log(f'我的导出页面（直跳）: {new_page.url}')
                        return new_page
                    except Exception as exc2:  # noqa: BLE001
                        self.ctx.log(f'直接打开我的导出地址失败: {str(exc2).splitlines()[0]}')
                        new_page.close()
                except Exception:  # noqa: BLE001
                    continue
            page.wait_for_timeout(500)
        self.ctx.log('未找到导出成功提示中的“我的导出”链接，直接用固定地址打开')
        new_page = page.context.new_page()
        new_page.goto(MY_EXPORTS_URL, wait_until='domcontentloaded', timeout=60_000)
        new_page.wait_for_timeout(1_000)
        self.ctx.log(f'我的导出页面: {new_page.url}')
        return new_page

    def _poll_and_download(self, page: Page, task_time: datetime, start: datetime, end: datetime) -> ExportResult:
        interval = float(self.cfg.get('export.poll_interval_seconds', 10))
        timeout = float(self.cfg.get('export.timeout_seconds', 1800))
        deadline = datetime.now().timestamp() + timeout
        self._shot(page, 'my-exports')
        earliest = next_task_earliest(task_time, self._last_task_created)
        while datetime.now().timestamp() < deadline:
            # 导出列表不会自动更新，必须刷新页面才能看到最新导出状态
            try:
                page.reload(wait_until='domcontentloaded', timeout=60_000)
            except Exception as exc:  # noqa: BLE001
                self.ctx.log(f'刷新我的导出页面失败: {str(exc).splitlines()[0]}')
            page.wait_for_timeout(3_000)
            row = self._wait_task_row(page, earliest, timeout=15_000)
            if row is not None:
                text = row.inner_text()
                created = self._parse_created(text)
                if created is not None:
                    self._last_task_created = created
                if '成功' in text:
                    return self._download(row, start, end)
                if '失败' in text:
                    self._shot(page, 'export-failed', force=True)
                    return ExportResult(status='failed', message='我的导出显示导出失败')
            page.wait_for_timeout(int(interval * 1000))
        self._shot(page, 'export-timeout', force=True)
        self._dump_page(page)
        return ExportResult(status='unknown', message='等待导出状态超时，请到“我的导出”核对任务记录')

    def _wait_task_row(self, page: Page, earliest: datetime, timeout: float = 15_000):
        """刷新后表格异步渲染，限时等目标行出现。"""
        deadline = datetime.now().timestamp() + timeout / 1000
        while datetime.now().timestamp() < deadline:
            row = self._find_task_row(page, earliest)
            if row is not None:
                return row
            page.wait_for_timeout(800)
        return None

    def _find_task_row(self, page: Page, earliest: datetime):
        """按创建时间定位本次提交的任务行（可能在 iframe 内）；
        无时间的行与上一片已下载过的同名文件行都跳过，避免重复下载旧文件。"""
        for root in self._roots(page):
            try:
                rows = root.locator('tr', has_text='订单全字段报表')
                for index in range(rows.count()):
                    row = rows.nth(index)
                    created = self._parse_created(row.inner_text())
                    if created is None or created < earliest:
                        continue
                    try:
                        name = ' '.join((row.get_by_text('订单全字段报表', exact=False).first.inner_text() or '').split())
                    except Exception:  # noqa: BLE001
                        name = ''
                    if name and name == self._last_file_name:
                        continue
                    return row
            except Exception:  # noqa: BLE001
                continue
        return None

    @staticmethod
    def _parse_created(text: str) -> datetime | None:
        match = CREATED_RE.search(text)
        if match:
            try:
                return datetime.strptime(f'{match.group(1)} {match.group(2)}', '%Y-%m-%d %H:%M:%S')
            except ValueError:
                return None
        return None

    def _download(self, row, start: datetime, end: datetime) -> ExportResult:
        page = row.page
        link = row.get_by_text('订单全字段报表', exact=False).first
        # 取自“我的导出”的文件名：预览页不显示文件名，只有显示同一文件名的“文档下载”页才点“下载”
        file_name = ' '.join((link.inner_text() or '').split())
        target = self.download_dir / f'订单全字段报表_{start:%Y%m%d%H%M%S}-{end:%Y%m%d%H%M%S}.xlsm'
        # 记录下载流程新开的页签，结束后统一关闭
        before = set(self.browser_context.pages)
        self._downloads.clear()
        error = '下载链路未完成'
        for attempt in range(1, 4):
            popup = self._open_preview(page, link)
            if popup is None:
                error = f'第 {attempt} 次点击文件名未打开预览页'
                self.ctx.log(error)
                continue
            # 预览页先由 preview-doc 重定向到 preview-docV2，重定向前点“下载”无反应
            self._wait_preview_settled(popup)
            # 点文件名时站点会同时打开预览页和 EDM 文档下载页（偶尔令牌为空只报认证错误），
            # 优先用现成的文档下载页，避免再点预览页“下载”开出第二个重复的文档下载页
            doc_page = self._find_doc_page({page, popup}, file_name, 12)
            if doc_page is None:
                button = self._wait_download_button(popup, 30)
                if button is None:
                    error = f'第 {attempt} 次预览页未渲染出“下载”按钮: {popup.url[:120]}'
                    self.ctx.log(error)
                    self._shot(popup, f'preview-{attempt}', force=True)
                    self._close_new_pages(before)
                    continue
                try:
                    button.click(timeout=8_000)
                except Exception as exc:  # noqa: BLE001
                    self.ctx.log(f'第 {attempt} 次点预览页“下载”失败: {str(exc).splitlines()[0]}')
                doc_page = self._find_doc_page({page, popup}, file_name, 45)
            if doc_page is not None:
                # 只保留文档下载页，关掉预览页与令牌失效等无效页签
                self._close_new_pages(before, keep={doc_page})
                self.ctx.log(f'文档下载页文件名一致: {file_name}，点击“下载”')
                doc_button = self._wait_download_button(doc_page, 10)
                if doc_button is not None:
                    try:
                        doc_button.click(timeout=8_000)
                    except Exception as exc:  # noqa: BLE001
                        self.ctx.log(f'第 {attempt} 次点文档下载页“下载”失败: {str(exc).splitlines()[0]}')
                if self._wait_download(120):
                    break
                self._shot(doc_page, f'doc-{attempt}', force=True)
                error = f'第 {attempt} 次点文档下载页“下载”后 120 秒内未收到下载事件'
            else:
                if self._wait_download(5):
                    break
                error = f'第 {attempt} 次未出现显示文件名 {file_name} 的文档下载页'
                self._shot(popup, f'preview-{attempt}', force=True)
            self.ctx.log(error)
            self._close_new_pages(before)
        if self._downloads:
            self._downloads[0].save_as(str(target))
            self._last_file_name = file_name
            self._close_new_pages(before)
            return ExportResult(status='success', file=target, message=f'已下载 {target.name}')
        raise ExportError(error)

    def _close_new_pages(self, before: set, keep: set | None = None) -> None:
        """关闭下载过程中新开的页签（可按 keep 保留需要的页签）。"""
        keep = keep or set()
        for p in list(self.browser_context.pages):
            if p in before or any(p is k for k in keep):
                continue
            try:
                if not p.is_closed():
                    p.close()
            except Exception:  # noqa: BLE001
                pass

    def _open_preview(self, page: Page, link):
        """点“我的导出”里的文件名，新开的页签就是预览页（PWP 伙伴工作台，右上角有“下载”）。"""
        try:
            with page.context.expect_page(timeout=15_000) as popup_info:
                link.click()
            popup = popup_info.value
        except Exception:  # noqa: BLE001
            return None
        popup.wait_for_load_state('domcontentloaded')
        return popup

    def _wait_preview_settled(self, page_obj: Page, timeout: float = 15) -> None:
        deadline = datetime.now().timestamp() + timeout
        while datetime.now().timestamp() < deadline:
            if 'preview-docV2' in page_obj.url:
                page_obj.wait_for_timeout(1_500)
                return
            page_obj.wait_for_timeout(500)

    def _find_doc_page(self, exclude, file_name: str, timeout: float = 45):
        """找显示本次文件名的文档下载页（预览页无文件名、令牌失效页只有报错文字，都被跳过）。"""
        excluded = exclude if isinstance(exclude, (set, frozenset, list, tuple)) else {exclude}
        deadline = datetime.now().timestamp() + timeout
        while datetime.now().timestamp() < deadline:
            if self._downloads:
                return None
            for p in self.browser_context.pages:
                try:
                    if p in excluded or p.is_closed() or not self._page_has_file_name(p, file_name):
                        continue
                    if self._find_download_button(p) is not None:
                        return p
                except Exception:  # noqa: BLE001
                    continue
            time.sleep(0.8)
        return None

    def _page_has_file_name(self, page_obj: Page, file_name: str) -> bool:
        """页面文本是否包含上一步点击的文件名（去空白后比较，页面常带换行或缩进）。"""
        name = ''.join(file_name.split())
        if not name:
            return False
        text = ''.join(self._page_text(page_obj).split())
        if name in text:
            return True
        # 页面标题可能省略扩展名
        stem = name.rsplit('.', 1)[0]
        return bool(stem) and stem in text

    def _wait_download(self, seconds: float) -> bool:
        deadline = datetime.now().timestamp() + seconds
        while datetime.now().timestamp() < deadline:
            if self._downloads:
                return True
            try:
                self.browser_context.pages[0].wait_for_timeout(300)
            except Exception:  # noqa: BLE001
                time.sleep(0.3)
        return bool(self._downloads)

    def _visible_download_button(self, root):
        """可见且可用的“下载”按钮（文档下载页还藏着一枚 display:none 的同名按钮）。"""
        try:
            buttons = root.locator('button:visible, [role="button"]:visible').filter(has_text=DOWNLOAD_BUTTON_RE)
            for index in range(buttons.count()):
                button = buttons.nth(index)
                if button.is_enabled():
                    return button
        except Exception:  # noqa: BLE001
            return None
        return None

    def _find_download_button(self, page_obj: Page):
        for root in self._roots(page_obj):
            button = self._visible_download_button(root)
            if button is not None:
                return button
        return None

    def _wait_download_button(self, page_obj: Page, timeout: float = 60):
        """等页面把“下载”按钮渲染出来（弹窗页多先显示 LOADING）。"""
        deadline = datetime.now().timestamp() + timeout
        while datetime.now().timestamp() < deadline:
            button = self._find_download_button(page_obj)
            if button is not None:
                return button
            page_obj.wait_for_timeout(800)
        return None
