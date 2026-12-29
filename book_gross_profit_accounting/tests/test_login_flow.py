from book_gross_profit.adapters.huawei_export import HuaweiExporter, LOGIN_URL_PART, is_login_page, login_frame

REPORT_URL = 'https://partner.huawei.com/eplusweb/#/cn/group/order-full-field-report?menuLeftStyle=true'
LOGIN_URL = 'https://uniportal.huawei.com/uniportal1/login-pc.html?redirect=xxx#/passwordLogin'


class FakeCtx:
    def __init__(self, root):
        self.root = root
        self.logs = []

    def log(self, message):
        self.logs.append(message)


class FakeLocator:
    def __init__(self, count):
        self._count = count

    @property
    def first(self):
        return self

    def count(self):
        return self._count


class FakeFrame:
    def __init__(self, page):
        self._page = page

    def get_by_text(self, text, exact=False):
        return FakeLocator(1 if self._page.form_visible else 0)


class FakePage:
    def __init__(self, url, form_visible=False, password_inputs=0, frames=None):
        self.url = url
        self.form_visible = form_visible
        self.password_inputs = password_inputs
        self.frames = list(frames or [])
        self.main_frame = self
        self.waits = 0

    def frame_locator(self, selector):
        return FakeFrame(self)

    def locator(self, selector):
        return FakeLocator(self.password_inputs)

    def wait_for_timeout(self, ms):
        self.waits += 1

    def goto(self, url, wait_until=None):
        self.url = url

    def wait_for_load_state(self, state, timeout=None):
        pass


class RedirectPage(FakePage):
    """模拟 SPA 会话失效：打开 partner 壳页后再被前端跳到 Uniportal 登录页。"""

    def __init__(self, redirect_after=2, **kwargs):
        super().__init__(REPORT_URL, **kwargs)
        self._redirect_after = redirect_after

    def wait_for_timeout(self, ms):
        super().wait_for_timeout(ms)
        if self.waits >= self._redirect_after:
            self.url = LOGIN_URL


def make_exporter(tmp_path):
    return HuaweiExporter(cfg=None, ctx=FakeCtx(tmp_path), download_dir=tmp_path / 'dl')


def test_wait_report_form_ready(tmp_path):
    page = FakePage(REPORT_URL, form_visible=True)
    assert make_exporter(tmp_path)._wait_report_form(page, timeout=5_000) == 'ready'


def test_wait_report_form_returns_login_on_redirect(tmp_path):
    page = RedirectPage()
    assert make_exporter(tmp_path)._wait_report_form(page, timeout=60_000) == 'login'
    # 重定向后应尽快返回，而不是在登录页干等满超时
    assert page.waits < 10


def test_wait_report_form_timeout(tmp_path):
    page = FakePage(REPORT_URL)
    assert make_exporter(tmp_path)._wait_report_form(page, timeout=20) == 'timeout'


def test_ensure_report_ready_runs_login_flow(tmp_path):
    he = make_exporter(tmp_path)
    page = RedirectPage()
    calls = []

    def fake_login(p):
        calls.append(LOGIN_URL_PART in p.url)
        p.url = REPORT_URL
        p.form_visible = True

    he.ensure_logged_in = fake_login
    assert he._ensure_report_ready(page, REPORT_URL) == 'ready'
    assert calls == [True]


def test_ensure_report_ready_stays_login_after_rounds(tmp_path):
    he = make_exporter(tmp_path)
    # 登录一直不成功（仍能看到密码框），最多尝试 login_rounds + 1 次后放弃
    page = FakePage(LOGIN_URL, password_inputs=1)
    calls = []
    he.ensure_logged_in = lambda p: calls.append(1)
    assert he._ensure_report_ready(page, REPORT_URL, login_rounds=2) == 'login'
    assert len(calls) == 3


class FakeInput:
    def __init__(self):
        self.value = None
        self.clicks = 0
        self.on_click = None

    @property
    def first(self):
        return self

    def fill(self, value):
        self.value = value

    def click(self, timeout=None):
        self.clicks += 1
        if self.on_click:
            self.on_click()

    def count(self):
        return 0


class LoginFrame:
    """报表 iframe 内渲染的 Uniportal 登录页。"""

    def __init__(self, url=LOGIN_URL):
        self.url = url
        self.locs = {}
        self.on_login_click = None

    def locator(self, selector):
        if selector not in self.locs:
            inp = FakeInput()
            if 'login-btn' in selector:
                inp.on_click = lambda: self.on_login_click and self.on_login_click()
            self.locs[selector] = inp
        return self.locs[selector]


class FakeLogger:
    def warning(self, message):
        pass


class LoginCtx(FakeCtx):
    def __init__(self, root):
        super().__init__(root)
        self.logger = FakeLogger()
        self.events = []

    def emit(self, event, **payload):
        self.events.append((event, payload))

    def poll_continue(self, timeout_seconds=0.1):
        return False


class FakeCfg:
    def get(self, key, default=None):
        return {'huawei.account': 'acc', 'huawei.password': 'pwd', 'login.wait_seconds': 5}.get(key, default)


def test_login_detected_inside_iframe(tmp_path):
    # 主页面仍停在 partner 报表页，只有 iframe 跳到了 Uniportal 登录页
    frame = LoginFrame()
    page = FakePage(REPORT_URL, frames=[frame])
    assert is_login_page(page)
    assert login_frame(page) is frame
    assert make_exporter(tmp_path)._wait_report_form(page, timeout=5_000) == 'login'


def test_ensure_logged_in_fills_form_in_iframe(tmp_path):
    frame = LoginFrame()
    page = FakePage(REPORT_URL, frames=[frame])
    ctx = LoginCtx(tmp_path)
    he = HuaweiExporter(cfg=FakeCfg(), ctx=ctx, download_dir=tmp_path / 'dl')
    # 登录成功后 iframe 跳回报表，登录页消失
    frame.on_login_click = lambda: setattr(
        frame, 'url', 'https://partner.huawei.com/eorder/epartner/web#/order/channel/report/china?menuFlag=1')
    he.ensure_logged_in(page)
    assert frame.locs['#username, input[autocomplete="username"], input[type="text"]:visible'].value == 'acc'
    assert frame.locs['#password, input[type="password"]'].value == 'pwd'
    assert frame.locs['#login-btn'].clicks == 1
