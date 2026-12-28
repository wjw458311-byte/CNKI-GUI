"""知网期刊题录导出。首轮保存有效行，第二轮按实际缺口补录。"""
import csv
import hashlib
import json
import re
import shutil
import sys
import time
import unicodedata
from collections import Counter, deque
from contextlib import ExitStack, contextmanager
from dataclasses import dataclass, field
from pathlib import Path
from tempfile import TemporaryDirectory
from threading import Event

from playwright.sync_api import Error as BrowserError, TimeoutError as BrowserTimeout, sync_playwright

import cnki_merge as CM

BASE = Path(__file__).resolve().parent
UD = BASE / "edge_profile_copy"
OUT, DST = CM.SRC, CM.DST
DONE_FILE = OUT / "_已完成_期刊.txt"
NOT_FOUND = "【未找到】"
EXPORT_LABEL = re.compile(
    r"^(?:SrcDatabase|Title|Author|Organ|Source|Keyword|Summary|PubTime|FirstDuty|Fund|"
    r"Year|Volume|Period|PageCount|CLC|ISSN|URL|DOI)\s*[-－–—]", re.I)
VPN_HOME = "https://vpn2.qhnu.edu.cn/login"
ADV = "https://kns.cnki.net/kns8s/AdvSearch"
SOURCE_BOX = "div.input-box:has(span[data-value='LY']) input[type=text]"
PER, LIMIT, CAP = 50, 500, CM.CAP
VERIFY_TIMEOUT = 600
SEARCH_READY_TIMEOUT = 8
SEARCH_MANUAL_TIMEOUT = 120
PAGE_INTERVAL = 1.8
SELECTION_SETTLE = 1.0
STOP = False
LOG = None
VERIFYING = None


@dataclass
class Notice:
    message: str
    deadline: float
    focus: Event = field(default_factory=Event)


@dataclass
class JournalStats:
    journal: str = ""
    started: float = field(default_factory=time.monotonic)
    target: int = 0
    verified: int = 0
    verifications: int = 0
    wait_seconds: float = 0
    shortfall: int = 0

    def record(self, status):
        elapsed = time.monotonic() - self.started
        if self.shortfall:
            status += f"（已保存批次缺{self.shortfall}条）"
        rate = f"{(self.verified)/self.target:.1%}" if self.target else ""
        log(f"《{self.journal}》{status}，耗时 {elapsed:.1f} 秒，验证 {self.verifications} 次，"
            f"等待 {self.wait_seconds:.1f} 秒，导出行数 {self.verified} 条，"
            f"已核验位置 {self.verified}/{self.target} {rate}")
        path = OUT / "CNKI_运行统计.csv"
        try:
            with path.open("a", encoding="utf-8-sig", newline="") as file:
                writer = csv.writer(file)
                if not file.tell():
                    writer.writerow(["记录时间", "刊名", "状态", "总耗时(秒)", "验证次数",
                                     "验证及登录等待(秒)", "已核验条数", "目标条数", "核验进度"])
                name = self.journal
                if name.startswith(("=", "+", "-", "@")):
                    name = "'" + name
                writer.writerow([time.strftime("%Y-%m-%d %H:%M:%S"), name, status,
                                 round(elapsed, 1), self.verifications, round(self.wait_seconds, 1),
                                 self.verified, self.target, rate])
        except OSError as exc:
            log(f"统计文件写入失败，导出结果不受影响。{exc}")


class Stopped(Exception):
    """用户停止。"""


class PauseQueue(Exception):
    """需要人工干预，不能继续请求下一本。"""


class MissingSource(Exception):
    """按清单口径，完整刊名未匹配到来源。"""


class BatchError(Exception):
    """当前窗口的位置、勾选或导出结果不符合预期。"""


class IncompleteExport(BatchError):
    """下载响应结构异常或记录数量不完整，记录异常并继续下一刊。"""


def log(message):
    if LOG:
        LOG(str(message))
    else:
        print(message, flush=True)


def record_failure(journal, error, stage=""):
    # 界面滚动后仍可核查失败原因。只保留业务诊断，不记录网址或浏览器调用栈。
    reason = str(error).splitlines()[0] if isinstance(error, (BatchError, PauseQueue)) and str(error) else type(error).__name__
    if isinstance(error, BrowserError):
        detail = re.search(r"Timeout \d+ms exceeded|net::ERR_[A-Z_]+|Target page, context or browser has been closed|intercepts pointer events|Execution context was destroyed", str(error))
        if detail:
            reason += " " + detail.group()
    if stage:
        reason = f"[{stage}] {reason}"
    reason = re.sub(r"https?://\S+", "[网址已省略]", reason)[:220]
    try:
        with (OUT / "CNKI_异常记录.log").open("a", encoding="utf-8") as file:
            file.write(f"{time.strftime('%Y-%m-%d %H:%M:%S')} 《{journal}》 {reason}\n")
    except OSError:
        log("未能写入异常记录，请查看界面日志。")


def check_stop():
    if STOP:
        raise Stopped()


def sound_alert():
    try:
        import winsound
        winsound.MessageBeep(winsound.MB_ICONEXCLAMATION)
    except (ImportError, RuntimeError, OSError):
        if sys.stdout:
            print("\a", end="", flush=True)


def show_browser(pg):
    """只还原脚本控制的验证窗口。浏览器不支持窗口管理时仍尝试激活标签。"""
    try:
        client = pg.context.new_cdp_session(pg)
        try:
            window = client.send("Browser.getWindowForTarget")
            if window["bounds"].get("windowState") == "minimized":
                client.send("Browser.setWindowBounds", {
                    "windowId": window["windowId"], "bounds": {"windowState": "normal"}})
        finally:
            client.detach()
    except BrowserError:
        pass
    if not pg.is_closed():
        pg.bring_to_front()


def _done_entries():
    """按原刊名索引，兼容未带标注的旧名单。"""
    entries = {}
    if DONE_FILE.exists():
        for line in DONE_FILE.read_text(encoding="utf-8-sig").splitlines():
            line = line.strip()
            name = line.removesuffix(NOT_FOUND).strip()
            if name:
                entries[name] = line.endswith(NOT_FOUND)
    return entries


def _load_done():
    return set(_done_entries())


def _save_done(journal, *, missing=False):
    entries = _done_entries()
    entries[journal] = missing
    CM.atomic_write(DONE_FILE, "".join(
        name + (NOT_FOUND if entries[name] else "") + "\n" for name in sorted(entries)))


def _find_edge():
    for browser in ("Microsoft/Edge/Application/msedge.exe", "Google/Chrome/Application/chrome.exe"):
        for root in ("C:/Program Files (x86)", "C:/Program Files"):
            path = Path(root) / browser
            if path.is_file():
                return str(path)
    return shutil.which("msedge") or shutil.which("chrome")


def clear_cache(reason="手动清理"):
    """只在空闲时由界面调用，不删除登录数据。"""
    for folder in ("Profile 1", "Default"):
        for name in ("Cache", "Code Cache", "GPUCache"):
            path = UD / folder / name
            if path.is_dir():
                shutil.rmtree(path)
    log(f"已清理浏览器缓存（{reason}）")


def _vpn_creds():
    try:
        text = (BASE / "key.txt").read_text(encoding="utf-8")
    except (OSError, UnicodeError):
        return None
    user = re.search(r"(?:用户名|账号|学号)\s*[：:]\s*(\S+)", text)
    password = re.search(r"密码\s*[：:]\s*(\S+)", text)
    if user and password:
        return user[1], password[1]


# 验证后知网可能保留透明、移出屏幕或已清空的验证层。
# URL、iframe 名称和容器尺寸都不能单独证明仍在验证。
VISIBLE_JS = r"""e => {
    if (!e || !e.getClientRects().length) return false;
    if (e.checkVisibility && !e.checkVisibility({checkOpacity:true, checkVisibilityCSS:true}))
        return false;
    const r = e.getBoundingClientRect();
    let x1 = Math.max(0,r.left), x2 = Math.min(innerWidth,r.right);
    let y1 = Math.max(0,r.top), y2 = Math.min(innerHeight,r.bottom);
    for (let p=e; p; p=p.parentElement) {
        const s = getComputedStyle(p);
        if (s.visibility !== 'visible' || Number(s.opacity) === 0) return false;
        if (p === e || p === document.body || p === document.documentElement) continue;
        const b = p.getBoundingClientRect();
        if (s.overflowX !== 'visible') {x1=Math.max(x1,b.left); x2=Math.min(x2,b.right)}
        if (s.overflowY !== 'visible') {y1=Math.max(y1,b.top); y2=Math.min(y2,b.bottom)}
    }
    return x2 > x1 && y2 > y1;
}"""

STATUS_JS = r"""() => {
    const visible = VISIBLE_FUNCTION;
    const body = document.body;
    if (!body) return "";
    const text = body.innerText || "";
    const limit = /访问过于频繁|操作过于频繁|访问频率过高|访问受限|请求过于频繁|请稍后再试|已达.{0,8}上限/;
    const prompt = /请完成(安全)?验证|请依次点击|拖动.{0,15}(拼图|滑块)|滑块验证|^安全验证$|请进行人机验证|完成验证后即可继续|请点击下图|向右滑动.{0,12}验证/m;
    if (limit.test(text)) return "limit";
    if (prompt.test(text)) {
        const nodes = document.createTreeWalker(body, NodeFilter.SHOW_TEXT);
        while (nodes.nextNode()) {
            const node = nodes.currentNode, el = node.parentElement;
            if (!prompt.test(node.nodeValue.trim()) || !visible(el)) continue;
            const range = document.createRange();
            range.selectNodeContents(node);
            if ([...range.getClientRects()].some(r => r.width && r.height &&
                r.right > 0 && r.left < innerWidth && r.top < innerHeight && r.bottom > 0))
                return "verify:可见验证提示";
        }
    }
    const panels = [...document.querySelectorAll(
        '#tCaptchaDyMainWrap,.tencent-captcha-dy__warp,.geetest_panel,.nc-container,.verifybox,.captcha')];
    if (/\/(captcha|verify)(\/|\.|$)/i.test(location.pathname) &&
        !document.querySelector("input.btn-search,table.result-table-list,#litoexcel")) panels.push(body);
    for (const panel of panels) {
        if (!visible(panel) || /验证成功|验证通过|已通过验证/.test(panel.innerText)) continue;
        if ([...panel.querySelectorAll('canvas,img,[role=slider],.nc_iconfont.btn_slide,.geetest_slider_button')]
            .some(e => visible(e) && e.offsetWidth >= 24 && e.offsetHeight >= 20))
            return "verify:可见验证控件";
    }
    if (visible(document.querySelector("#TextBoxPwd")) || /(?:中国知网|CNKI)\s*[-－—]\s*登录/i.test(document.title))
        return "login:知网登录";
    return "";
}""".replace("VISIBLE_FUNCTION", VISIBLE_JS)


def page_block(pg):
    """只检查屏幕上可见的嵌套框架，单个过期框架不阻塞整页。"""
    try:
        state = pg.evaluate(STATUS_JS)
    except BrowserError:
        return ("", "") if pg.is_closed() else ("loading", "页面切换中")
    if state:
        kind, _, reason = state.partition(":")
        return kind, reason
    visible = {pg.main_frame}
    for frame in pg.frames[1:]:
        if frame.parent_frame not in visible:
            continue
        try:
            handle = frame.frame_element()
            try:
                if not handle.evaluate(VISIBLE_JS):
                    continue
                visible.add(frame)
                state = frame.evaluate(STATUS_JS)
                if state:
                    kind, _, reason = state.partition(":")
                    return kind, "嵌入页的" + reason
            finally:
                handle.dispose()
        except BrowserError:
            continue
    return "", ""


def page_status(pg):
    return page_block(pg)[0]


def search_button_status(pg):
    """只读记录按钮状态及其上方的元素，不保存网页内容、截图或登录数据。"""
    try:
        return pg.evaluate(r"""() => {
            const buttons = [...document.querySelectorAll('input.btn-search')];
            const candidates = buttons.filter(e => e.getClientRects().length &&
                getComputedStyle(e).visibility === 'visible');
            const b = candidates[0];
            if (!b) return '没有可见检索按钮';
            if (b.matches(':disabled') || b.getAttribute('aria-disabled') === 'true')
                return '检索按钮处于禁用状态';
            const r = b.getBoundingClientRect();
            const left = Math.max(0,r.left), right = Math.min(innerWidth,r.right);
            const top = Math.max(0,r.top), bottom = Math.min(innerHeight,r.bottom);
            if (right <= left || bottom <= top) return '检索按钮不在可见屏幕范围';
            const hit = document.elementFromPoint((left+right)/2, (top+bottom)/2);
            const identify = e => e ? e.tagName.toLowerCase() +
                (e.id ? '#' + e.id : '') +
                [...e.classList].slice(0,3).map(c => '.'+c).join('') : '无';
            if (hit !== b && !b.contains(hit))
                return '检索按钮被遮挡：' + identify(hit).slice(0,100);
            if (candidates.length > 1) return '存在多个可见检索按钮，首个未通过可点击检查';
            return '检索按钮尚未通过可点击检查';
        }""")
    except BrowserError:
        return "页面正在变化，无法读取按钮状态"


class Session:
    def __init__(self, context):
        self.ctx = context
        self.page = context.pages[0] if context.pages else context.new_page()
        self.adv = ""
        self.ignored = set(context.pages) - {self.page}
        self.alert = None
        self.verify_notice = False
        self.last_turn = 0
        self.stats = JournalStats()
        self.recent_checks = deque(maxlen=3)
        self.selection_requests = set()
        self.selection_activity = 0.0
        self.selection_snapshot = None
        context.on("dialog", self.dialog)
        context.on("response", self.response)
        context.on("request", self.selection_request)
        context.on("requestfinished", self.selection_finished)
        context.on("requestfailed", self.selection_finished)
        context.set_default_timeout(6000)

    def selection_request(self, request):
        # 只被动观察结果页 XHR/fetch 的起止，不读取请求地址、内容或凭据。
        if request.resource_type not in ("xhr", "fetch"):
            return
        try:
            if request.frame.page == self.page:
                self.selection_requests.add(request)
                self.selection_activity = time.monotonic()
        except BrowserError:
            pass

    def selection_finished(self, request):
        if request in self.selection_requests:
            self.selection_requests.discard(request)
            self.selection_activity = time.monotonic()

    def response(self, response):
        if response.status == 429 and response.request.resource_type in ("document", "xhr", "fetch", "other"):
            # 下载请求也可能属于 other。只提示站点指定的等待时间，绝不自动重试限流请求。
            retry = response.headers.get("retry-after", "").strip()
            hint = f"站点要求至少等待 {retry} 秒。" if retry.isascii() and retry.isdigit() else ""
            self.alert = PauseQueue("网站返回 HTTP 429，已停止请求，请稍后续跑。" + hint)

    def dialog(self, dialog):
        msg = dialog.message.strip()
        if dialog.type == "alert":
            dialog.accept()
        elif dialog.type == "confirm" and "500" not in msg and re.search("清除|清空", msg):
            dialog.accept()
            return
        else:
            dialog.dismiss()
        if isinstance(self.alert, PauseQueue):
            return
        if re.search("受限|频繁|频率过高|请稍后再试|已达.{0,8}上限|429", msg):
            self.alert = PauseQueue(f"网站限制访问：{msg[:80]}")
        elif dialog.type == "alert" and re.search("验证|滑块|拼图", msg):
            self.verify_notice = True
        elif "500" in msg and re.search("选择|选取|不能超过", msg):
            self.alert = BatchError("触发 500 条选择上限，停止本次勾选")
        else:
            self.alert = BatchError(f"网站弹窗：{msg[:80]}")

    def wait_for_challenge(self):
        for _ in range(12):
            check_stop()
            self.page.wait_for_timeout(250)
            if any(page_status(pg) in ("verify", "login") for pg in self.ctx.pages
                   if pg not in self.ignored):
                return True
        return False

    def page_interval(self):
        cutoff = time.monotonic() - 600
        return PAGE_INTERVAL * (1 + sum(t >= cutoff for t in self.recent_checks))

    def guard(self, navigation=None):
        """验证期间仅观察页面，不翻页、不重登、不关验证窗口。返回暂停时长。"""
        global VERIFYING
        previous_notice = VERIFYING
        check_stop()
        start = time.monotonic()
        active = None
        kind = None
        try:
            while True:
                check_stop()
                if navigation:
                    navigation()
                blocked = None
                for pg in reversed(self.ctx.pages):
                    if pg in self.ignored or pg.is_closed():
                        continue
                    state, reason = page_block(pg)
                    if state == "limit":
                        raise PauseQueue("网站提示访问受限或操作频繁，已保留断点，请稍后再运行。")
                    if state in ("verify", "login") or (state == "loading" and pg == active):
                        blocked = pg
                        break
                if self.alert:
                    error, self.alert = self.alert, None
                    raise error
                if self.verify_notice:
                    self.verify_notice = False
                    if not blocked:
                        # 原生提示确认后，站点可能异步创建验证页。
                        if not self.wait_for_challenge():
                            raise PauseQueue("网站要求验证，未找到可操作的验证窗口，已保留断点。")
                        continue
                if not blocked:
                    if active:
                        if kind == "verify":
                            self.recent_checks.append(time.monotonic())
                            log(f"近期出现验证，最短翻页间隔调整为 {self.page_interval():.1f} 秒。")
                        log("验证或登录窗口已消失，继续核对当前步骤。")
                        return time.monotonic() - start
                    return 0
                if blocked != active or (state != "loading" and state != kind):
                    active = blocked
                    kind = state
                    if kind == "verify":
                        self.stats.verifications += 1
                    action = "安全验证" if kind == "verify" else "登录"
                    name = f"《{self.stats.journal}》" if self.stats.journal else ""
                    VERIFYING = Notice(f"{name}请在浏览器中完成{action}", start + VERIFY_TIMEOUT)
                    log(f"{VERIFYING.message}（{reason}），最多等待 10 分钟，可点停止。")
                    sound_alert()
                    show_browser(active)
                elif VERIFYING.focus.is_set():
                    VERIFYING.focus.clear()
                    show_browser(active)
                if time.monotonic() - start >= VERIFY_TIMEOUT:
                    raise PauseQueue("等待人工验证或登录超时，已保留断点。")
                self.page.wait_for_timeout(500)
        finally:
            if active:
                self.stats.wait_seconds += time.monotonic() - start
            VERIFYING = previous_notice

    def wait(self, probe, message, timeout=25, *, navigation=False, timeout_error=BatchError):
        end = time.monotonic() + timeout
        while True:
            try:
                end += self.guard(probe if navigation else None)
                result = probe()
                if result is not None and result is not False:
                    return result
            except BrowserError as exc:
                if self.page.is_closed() or "context was destroyed" not in str(exc).lower():
                    raise
            if time.monotonic() >= end:
                raise timeout_error(message)
            self.page.wait_for_timeout(180)

    def follow(self, link, selector):
        before = set(self.ctx.pages)
        origin = self.page
        link.click()

        # 新标签页已就绪时，先切换检测范围，再检查该页是否需要人工验证。
        # 否则旧入口页残留的验证组件可能让新检索页永远无法接管。
        def opened():
            for pg in reversed(self.ctx.pages):
                if pg != origin and pg in before:
                    continue
                if pg.locator(selector).first.is_visible():
                    if pg != origin:
                        self.ignored.add(origin)
                    self.page = pg
                    return pg

        self.wait(opened, "未能进入知网或高级检索", 40, navigation=True)

    def connect(self):
        pg = self.page
        pg.goto(VPN_HOME, wait_until="domcontentloaded", timeout=60000)
        link = pg.get_by_role("link", name=re.compile("CNKI", re.I)).first
        cas = pg.get_by_text("CAS统一身份认证登录").first
        username = pg.locator("#username").first
        self.wait(lambda: link.is_visible() or cas.is_visible() or username.is_visible(),
                  "未找到学校认证入口")
        if not link.is_visible() and cas.is_visible():
            cas.click()
            self.wait(lambda: link.is_visible() or username.is_visible(), "学校登录页未打开")
        if not link.is_visible():
            self.guard()
            creds = _vpn_creds()
            if creds:
                try:
                    username.fill(creds[0])
                    pg.locator("#password").fill(creds[1])
                    pg.get_by_role("button", name="登录").first.click()
                except BrowserError:
                    raise PauseQueue("学校登录失败，请检查认证页面。") from None
            log("等待学校门户，如需登录请在浏览器中完成。")
            self.wait(link.is_visible, "学校登录超时", VERIFY_TIMEOUT)
        log("已找到学校门户入口，正在打开知网。")
        self.follow(link, "a:has-text('高级检索'):visible")
        log("正在打开高级检索，等待文献来源输入框。")
        self.follow(self.page.locator("a:has-text('高级检索'):visible").first, SOURCE_BOX + ":visible")
        self.adv = self.page.url
        log("已进入学校 WebVPN 知网高级检索。")

    def wait_search_button(self, pg, box, option, journal, total):
        """先正常等待，再提供人工处理页面的机会；始终不强制点击。"""
        global VERIFYING
        button = pg.locator("input.btn-search:visible").first

        def ready():
            try:
                button.click(trial=True, timeout=500)
                return True
            except BrowserTimeout:
                return False

        try:
            self.wait(ready, "检索按钮尚不可点击", SEARCH_READY_TIMEOUT)
            return button, None
        except BatchError:
            self.guard()
            # 来源联想菜单仍在、输入框仍持有焦点时，正常按 Tab 离开输入框。
            # 不隐藏遮挡层，不修改页面元素、检索条件或验证状态。
            if option.is_visible() and box.is_visible() and box.evaluate("e => e === document.activeElement"):
                pg.keyboard.press("Tab")
                try:
                    self.wait(ready, "离开来源输入框后检索按钮仍不可点击", 3)
                    log("已离开来源输入框，检索按钮恢复。")
                    return button, None
                except BatchError:
                    self.guard()

        reason = search_button_status(pg)
        selected_value = box.input_value(timeout=1000) if box.is_visible() else None
        log(f"《{journal}》来源已匹配，{reason}。保留页面，等待人工处理。")
        started = time.monotonic()
        previous_wait = self.stats.wait_seconds
        previous_notice = VERIFYING
        notice = Notice(f"《{journal}》请在 Edge 中处理遮挡或点击已选来源的检索按钮，勿修改条件",
                        started + SEARCH_MANUAL_TIMEOUT)
        VERIFYING = notice
        try:
            # 只监听搜索按钮的点击事件。人工已提交但结果还未加载时，也不重复提交。
            pg.evaluate(r"""selector => {
                const state = {clicked:false, source:null};
                const listener = event => {
                    if (event.target.closest?.('input.btn-search,button.btn-search')) {
                        state.clicked = true;
                        state.source = document.querySelector(selector)?.value ?? null;
                    }
                };
                document.addEventListener('click', listener, true);
                window.__cnkiSearchObserver = {
                    state, dispose: () => document.removeEventListener('click',listener,true)
                };
            }""", SOURCE_BOX)

            def observed():
                try:
                    state = pg.evaluate("() => window.__cnkiSearchObserver?.state ?? null")
                except BrowserError as exc:
                    if "context was destroyed" not in str(exc).lower():
                        raise
                    # 人工点击后正在导航，不能把新文档的按钮误当成未提交。
                    return True
                if state and state["clicked"] and state["source"] is not None:
                    if CM.norm(state["source"]) not in (CM.norm(selected_value or ""), CM.norm(journal)):
                        raise BatchError("人工提交时文献来源发生变化，未导出该刊")
                # 页面已跳转时，观察器自然消失；同样等待结果，不再点击。
                return state is None or state["clicked"]

            def check_source():
                if selected_value is not None and box.is_visible():
                    current = box.input_value(timeout=1000)
                    if CM.norm(current) not in (CM.norm(selected_value), CM.norm(journal)):
                        raise BatchError("等待期间文献来源发生变化，未自动提交该刊")

            sound_alert()
            show_browser(pg)
            while True:
                notice.deadline += self.guard()
                submitted = observed()
                # 人工已经提交时只读取结果，避免再发一次检索请求。
                try:
                    count = total() if submitted else None
                except BrowserError as exc:
                    if "context was destroyed" not in str(exc).lower():
                        raise
                    count = None
                if submitted and count is not None and (count > 0 or not box.is_visible()):
                    log("已检测到检索结果，继续核对题录。")
                    return None, count
                if not submitted:
                    check_source()
                if not submitted and ready() and not observed():
                    # trial 点击可能等待遮挡层消失；人工同时修改了来源时不得提交。
                    check_source()
                    log("检索按钮恢复，继续提交已选来源。")
                    self.submit_search(button)
                    return None, None
                if notice.focus.is_set():
                    notice.focus.clear()
                    show_browser(pg)
                if time.monotonic() >= notice.deadline:
                    if submitted:
                        raise BatchError("人工已提交检索，但结果未加载，跳过本刊。")
                    raise BatchError(f"检索按钮持续不可点击，未提交该刊（{search_button_status(pg)}）")
                pg.wait_for_timeout(250)
        finally:
            VERIFYING = previous_notice
            self.stats.wait_seconds = previous_wait + time.monotonic() - started
            if not pg.is_closed():
                try:
                    pg.evaluate("""() => {
                        window.__cnkiSearchObserver?.dispose();
                        delete window.__cnkiSearchObserver;
                    }""")
                except BrowserError:
                    pass

    def submit_search(self, button):
        try:
            button.click(timeout=10000)
        except BrowserTimeout as exc:
            self.guard()
            raise BatchError("检索提交超时，无法确认是否已提交，已停止重复请求。") from exc

    def search(self, journal, fresh=True):
        self.stage = "加载高级检索"
        pg = self.page
        self.guard()
        if fresh:
            pg.goto(self.adv, wait_until="domcontentloaded", timeout=60000)
        if fresh and (pg.url.startswith(VPN_HOME) or pg.locator("#username").first.is_visible()):
            log("学校登录已过期，重新连接。")
            self.adv = ""
            self.connect()
            pg = self.page
        self.stage = "填写文献来源"
        box = pg.locator(SOURCE_BOX).first
        self.wait(box.is_visible, "高级检索未就绪，请检查登录状态", 40)
        box.click()
        box.fill("")
        box.press_sequentially(journal, delay=50)
        pattern = "".join("[(（]" if c in "(（" else "[)）]" if c in ")）" else re.escape(c)
                          for c in journal)
        self.stage = "匹配完整刊名"
        option = pg.locator("label:visible").filter(has_text=re.compile(r"^\s*" + pattern + r"\s*$")).first
        self.wait(option.is_visible, f"未匹配到完整来源《{journal}》", 10, timeout_error=MissingSource)
        option.click()
        self.stage = "提交检索"

        def total():
            text = pg.evaluate("() => document.body?.innerText || ''")
            match = re.search(r"共找到\s*([\d,，]+)\s*条", text)
            if match:
                return int(re.sub("[,，]", "", match[1]))
            if "暂无数据" in text[:2000]:
                return 0

        button, count = self.wait_search_button(pg, box, option, journal, total)
        if button is not None:
            self.guard()
            self.submit_search(button)
        self.stage = "读取检索结果"
        if count is None:
            count = self.wait(total, "未读取到检索总数", 40)
        if count:
            self.wait(lambda: pg.locator("tr input.cbItem").count() > 0, "检索结果未加载")
        return count

    def prepare(self, target):
        self.stage = "准备结果页"
        menu = self.page.locator("#perPageDiv .sort-default:visible").first
        def probe():
            size = self.page.locator("table.result-table-list tr:visible input.cbItem").count()
            if size == min(PER, target):
                return "ready"
            if size and menu.is_visible():
                return "ready" if re.search(r"\b50\b", menu.inner_text(timeout=1000)) else "resize"
            return None
        if self.wait(probe, "结果页或每页条数菜单未加载", 30) == "resize":
            option = self.page.locator("#perPageDiv li[data-val='50'] a:visible, #perPageDiv li[data-val='50']:visible").last
            fallback = self.page.locator("#perPageDiv li:visible").filter(
                has_text=re.compile(r"^\s*50\s*(?:条(?:/页)?)?\s*$")).first
            def resized_or_open():
                if probe() == "ready":
                    return "ready"
                return "open" if option.is_visible() or fallback.is_visible() else None
            menu.hover()
            hover_end = time.monotonic() + 1.5
            if self.wait(lambda: resized_or_open() or
                         ("click" if time.monotonic() >= hover_end else None),
                         "等待每页条数菜单超时", 5) == "click":
                menu.click()
            if self.wait(resized_or_open, "每页 50 条选项未加载", 15) == "open":
                item = option if option.is_visible() else fallback
                link = item.locator("a:visible").first
                (link if link.is_visible() else item).click()
        return self.ready(target, 1)["titles"]

    def ready(self, target, number=None, selected=None, pick=False, checked=False, *,
              positions=None, expected_checked=None, expected_titles=None, settle=0):
        """同时验证页码、整页连续行号、条数和选中数。条件不符时绝不点击。"""
        last = {}
        stable_since = None
        stable_state = None
        def probe():
            nonlocal last, stable_since, stable_state
            if pick and self.selection_requests:
                return None
            last = self.page.evaluate(ROWS_JS, [target, number, selected, pick, PER, checked,
                                                positions, expected_checked, expected_titles])
            if settle:
                if not last["ready"] or self.selection_requests:
                    stable_since = None
                    return None
                now = time.monotonic()
                state = (last["page"], last["first"], last["size"], last["count"],
                         last["checked"], last.get("titles"))
                if stable_since is None or stable_state != state:
                    stable_since = now
                    stable_state = state
                if now - max(stable_since, self.selection_activity) < settle:
                    return None
            return last if last["ready"] else None
        try:
            return self.wait(probe, "结果页未就绪", 18)
        except BatchError as exc:
            raise BatchError(f"{exc}，期望第 {number or '当前'} 页 / 已选 {selected}，"
                             f"实际页码 {last.get('page')}，首行 {last.get('first')}，"
                             f"{last.get('size')} 行，已选 {last.get('count')}，"
                             f"本页实际勾选 {last.get('checked')}，"
                             f"待完成请求 {len(self.selection_requests)}") from exc

    def clear(self, target):
        self.selection_snapshot = None
        state = self.ready(target)
        if state["count"]:
            self.page.locator("a[href*='filenameClear']:visible, a:text-is('清除'):visible").first.click()
            state = self.ready(target, selected=0, expected_checked=[], settle=SELECTION_SETTLE)
        return state["page"]

    def goto(self, current, dest, target, selected):
        while current != dest:
            # 正常情况从上一批末页顺翻一次。仅在清除后回首页或断点续跑时跳页。
            check_stop()
            until = self.last_turn + self.page_interval()
            while (delay := until - time.monotonic()) > 0:
                check_stop()
                self.page.wait_for_timeout(min(delay, 0.25) * 1000)
            self.guard()
            links = self.page.locator(".pagesnums a[data-curpage]:visible")
            values = links.evaluate_all("els => els.map(a => +a.dataset.curpage).filter(Number.isInteger)")
            forward = current < dest
            jumps = [v for v in values if current < v <= dest or dest <= v < current]
            if dest not in jumps and abs(dest-current) > 1:
                # 仅使用可见的分页控件，提交后仍核对行号及勾选数量。
                box = self.page.locator(".pagesnums input:visible, .pages input.page-input:visible, "
                                        "#pageNum:visible, #pageInput:visible").first
                button = self.page.locator(".pagesnums, .pages").get_by_text(
                    re.compile(r"^(?:跳转|确定|GO)$", re.I)).filter(visible=True).first
                if box.is_visible() and box.is_editable() and button.is_visible():
                    box.fill(str(dest))
                    button.click()
                    self.last_turn = time.monotonic()
                    self.ready(target, dest, selected)
                    return
            if jumps:
                step = max(jumps) if forward else min(jumps)
                link = self.page.locator(f".pagesnums a[data-curpage='{step}']:visible").first
            else:
                step = current + (1 if forward else -1)
                link = self.page.locator("#PageNext:visible, #Page_next_top:visible" if forward
                                         else "#PagePrev:visible, #Page_prev_top:visible").first
            link.click()
            self.last_turn = time.monotonic()
            self.ready(target, step, selected)
            current = step

    def select(self, start, target, want):
        self.stage = f"从第{start}页选择题录"
        current = self.clear(target)
        titles = []
        self.row_ids = []
        for number in range(start, start + (want + PER - 1) // PER):
            count = len(titles)
            self.goto(current, number, target, count)
            page = self.ready(target, number, count, pick=True)
            if page.get("individual"):
                # 全选控件缺失时，不连续瞬间点击 50 个复选框。
                for position in range(len(page["titles"])):
                    self.ready(target, number, count + position, pick=True, positions=[position],
                               expected_checked=list(range(position)))
                    self.ready(target, number, count + position + 1,
                               expected_checked=list(range(position + 1)),
                               settle=SELECTION_SETTLE)
            titles.extend(page["titles"])
            after = self.ready(target, number, len(titles), checked=True,
                               settle=SELECTION_SETTLE)
            self.row_ids.extend(after["ids"] if after["titles"] == page["titles"]
                                else [None] * len(page["titles"]))
            if len(titles) == want or len(titles) % 250 == 0:
                log(f"第 {start} 页起已勾选 {len(titles)}/{want} 条。")
            current = number
        if len(titles) != want:
            raise BatchError(f"应选 {want} 条，实际 {len(titles)} 条")
        self.selection_snapshot = (target, current, want, list(range(len(page["titles"]))), None)
        return titles

    def pick_missing(self, target, page, titles, positions, already):
        """在当前页补选，避免回翻后目录变动或没有上一页按钮。"""
        checked = []
        for pos in positions:
            self.ready(target, page, already + len(checked), pick=True, positions=[pos],
                       expected_checked=checked, expected_titles=titles)
            checked.append(pos)
            self.ready(target, page, already + len(checked), expected_checked=checked,
                       expected_titles=titles, settle=SELECTION_SETTLE)
        self.selection_snapshot = (target, page, already + len(checked), checked, titles)

    def download(self, path):
        self.stage = "下载分件"
        pg = self.page
        self.guard()
        if self.selection_snapshot:
            target, number, count, checked, titles = self.selection_snapshot
            self.ready(target, number, count, expected_checked=checked, expected_titles=titles,
                       settle=SELECTION_SETTLE)
        # 知网可把同一命名窗口导航到同一个网址。仅凭页面对象或网址无法判定是否是新批次。
        before = {}
        for tab in self.ctx.pages:
            if tab in self.ignored or tab.is_closed():
                continue
            try:
                before[tab] = tab.evaluate("performance.timeOrigin")
            except BrowserError:
                before[tab] = None
        if not pg.evaluate("""() => {
            const item = document.querySelector("a[exporttype='selfDefine']");
            if (item) item.click();
            return !!item;
        }"""):
            for text in ("导出与分析", "导出文献"):
                pg.get_by_text(text, exact=True).first.hover()
            pg.locator("a[exporttype='selfDefine']:visible").first.click()

        def opened():
            for tab in reversed(self.ctx.pages):
                if tab.is_closed() or tab in self.ignored:
                    continue
                try:
                    # 新标签、原页导出和已重新加载的旧标签都可用，静止的旧导出页不能用。
                    if tab != pg and tab in before:
                        if before[tab] is None or tab.evaluate("performance.timeOrigin") == before[tab]:
                            continue
                    fields = tab.locator("input[name='newdefine_selfFiledList']")
                    if not fields.count():
                        fields = tab.get_by_role("checkbox", name=EXPORT_LABEL)
                    if fields.count():
                        return tab, fields
                except BrowserError:
                    if not tab.is_closed() and tab == pg:
                        raise
            return None

        ep, fields = self.wait(opened, "未检测到本批次新加载的自定义导出字段", 35)
        if ep != pg and ep in before:
            log("已确认知网复用了文献管理中心标签页，继续导出本批。")
        downloads = []
        on_download = downloads.append
        ep.on("download", on_download)
        try:
            self.wait(lambda: fields.count() >= 13, "导出字段未加载")
            fields.evaluate_all("els => els.forEach(e => {if (!e.checked && !e.disabled) e.click()})")
            self.wait(lambda: fields.evaluate_all(
                "els => els.filter(e => e.checked).length >= 13 && els.every(e => e.disabled || e.checked)"
            ), "导出字段未选全", 6)
            xls = ep.locator("#litoexcel:visible").first
            if not xls.is_visible():
                xls = ep.get_by_text(re.compile(r"^xls$", re.I)).filter(visible=True).first
            xls.click()
            self.wait(lambda: bool(downloads), "未收到 XLS 下载", 60)
            downloads[0].save_as(str(path))
        finally:
            ep.remove_listener("download", on_download)
            if ep != pg:
                if not ep.is_closed():
                    ep.close()
        if ep == pg and not pg.is_closed() and not STOP:
            pg.go_back(wait_until="domcontentloaded", timeout=20000)


# 在一次 JS 调用内核对并点击，避免先读到新页码、随后勾到上一页。
ROWS_JS = r"""([target, wanted, selected, pick, per, checked, positions, expectedChecked, expectedTitles]) => {
    const page = Number(document.querySelector('#curPageHid')?.value || (target <= per ? 1 : 0));
    const countText = document.querySelector('#selectCount')?.innerText.trim();
    const count = /^\d+$/.test(countText) ? Number(countText) : -1;
    const rows = [...document.querySelectorAll('table.result-table-list tr')]
        .filter(tr => tr.getClientRects().length && tr.querySelector('input.cbItem'));
    const numbers = rows.map(tr => Number(tr.innerText.match(/^\s*(\d+)/)?.[1]));
    const start = (page - 1) * per;
    const boxes = rows.map(tr => tr.querySelector('input.cbItem'));
    const result = {page, first:numbers[0], size:rows.length, count,
                    checked:boxes.filter(b => b.checked).length, ready:false};
    if (!(page >= 1) || (wanted !== null && page !== wanted) ||
        count < 0 || (selected !== null && count !== selected) ||
        rows.length !== Math.min(per, target-start) || !rows.length ||
        !numbers.every((n,i) => n === start+i+1)) return result;
    if (checked && rows.some(tr => !tr.querySelector('input.cbItem').checked)) return result;
    if (expectedChecked != null && boxes.some((b,i) => b.checked !== expectedChecked.includes(i))) return result;
    if (pick || checked || page === 1 || expectedTitles != null || expectedChecked != null) {
        result.titles = rows.map(tr => {
            const link = tr.querySelector('td.name a');
            const text = link?.innerText.trim();
            const full = link?.title.trim();
            if (full && text && /(?:…+|\.{3})$/.test(text)) {
                const prefix = text.replace(/(?:…+|\.{3})$/, '').trim();
                if (prefix && full.startsWith(prefix) && full.length > prefix.length) return full;
            }
            return text;
        });
        if (!result.titles.every(Boolean)) return result;
        // 只提取公开的题录编号，不保存链接、查询串或浏览器会话信息。
        result.ids = rows.map((tr,i) => {
            const box = boxes[i], link = tr.querySelector('td.name a');
            const id = box.getAttribute('data-filename') || link?.getAttribute('data-filename')
                || link?.href?.match(/[?&]filename=([a-z0-9_-]+)(?:&|$)/i)?.[1]
                || box.value.match(/(?:^|[!,:;|_])([a-z][a-z0-9_-]{1,15}\d{4}[a-z0-9_-]{3,18})(?:$|[!,:;|])/i)?.[1];
            if (!id || !/^[a-z0-9_-]{8,40}$/i.test(id) || !/\d/.test(id)) return null;
            return [id.toUpperCase(), ...['td.author','td.source','td.date'].map(
                s => tr.querySelector(s)?.innerText.trim() || '')];
        });
        if (expectedTitles != null && (result.titles.length !== expectedTitles.length ||
            result.titles.some((t,i) => t !== expectedTitles[i]))) return result;
    }
    if (pick) {
        const wantedBoxes = positions == null ? boxes : positions.map(i => boxes[i]);
        if (wantedBoxes.some(b => !b || b.checked || b.disabled) ||
            count + wantedBoxes.length > 500) return result;
        const all = document.querySelector('#selectCheckAll1');
        if (positions == null) {
            if (all && !all.checked && !all.disabled) all.click();
            else result.individual = true;
        } else for (const box of wantedBoxes) if (!box.checked) box.click();
    }
    result.ready = true;
    return result;
}"""


@contextmanager
def browser():
    exe = _find_edge()
    if not exe:
        raise PauseQueue("未找到 Edge 或 Chrome。")
    with sync_playwright() as pw:
        ctx = pw.chromium.launch_persistent_context(
            str(UD), executable_path=exe, headless=False, locale="zh-CN",
            viewport={"width": 1400, "height": 900}, accept_downloads=True)
        try:
            yield Session(ctx)
        finally:
            ctx.close()


def check_totals(counts):
    try:
        with browser() as session:
            session.adv = ADV
            for name, count in counts.items():
                total = session.search(name)
                log(f"{name} 知网 {total} 条，总表 {count} 条，目标差额 {min(total, CAP) - count}")
    except (BrowserError, BatchError, PauseQueue, MissingSource) as exc:
        log(f"联网核对未完成，已合并的文件保留。{str(exc)[:120]}")


def title_key(text):
    # XLS 中可能包含字面量 <sup>①</sup>，检索列表的 innerText 只包含 ①。
    text = re.sub(r"</?(?:sup|sub|i|em|b|strong|br)\s*/?>", "", text, flags=re.I)
    return re.sub(r"[\s\u00ad\u200b\ufeff]+", "", unicodedata.normalize("NFKC", text))


def validate(data, journal, want, seen, titles=None):
    """足量分件按实际行数验收，题名和唯一键不作为通过条件。"""
    if not data or len(data["rows"]) != want:
        actual = len(data["rows"]) if data else "不可解析"
        raise IncompleteExport(f"分件行数不符，应有 {want} 条，实际 {actual}")
    rows = data["rows"]
    for index, row in enumerate(rows, 1):
        if len(row) != 18:
            raise IncompleteExport(f"分件第 {index} 条有 {len(row)} 列，应为 18 列")
        if not row[1] or not row[4]:
            raise IncompleteExport(f"分件第 {index} 条题名或来源为空")
    keys = set()
    for row in rows:
        row[4] = journal  # 本刊精确检索包含曾用名，统一来源，保留每一行
        keys.add(CM.keyof(row))
    return keys


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def read_download(path, journal, want, seen, titles, *, allow_short=False):
    """允许短批时仍检查每行结构，拒绝超量文件。"""
    info = {}
    data = CM.parse(path, info)
    try:
        n = len(data["rows"]) if data else 0
        count = n if allow_short and 0 < n < want else want
        keys = validate(data, journal, count, seen, titles)
    except IncompleteExport as exc:
        details = f"文件 {info['bytes']} 字节，表格数据行 {info.get('table_rows', '未知')}"
        if info.get("issue"):
            details += "，" + info["issue"]
        if data and all(len(row) == 18 and row[1] for row in data["rows"]):
            expected = Counter(map(title_key, titles))
            actual = Counter(title_key(row[1]) for row in data["rows"])
            missing, extra = expected - actual, actual - expected
            details += f"，题名缺 {sum(missing.values())} / 多 {sum(extra.values())}"
            if missing:
                details += f"，缺失示例「{next(iter(missing))[:40]}」"
        raise IncompleteExport(f"{exc}（{details}）") from exc
    return data, keys


def download_batch(session, journal, target, start, want, path):
    """首轮只重试无法使用的文件，有效短批交给第二轮。"""
    for attempt in range(2):
        check_stop()
        try:
            if attempt:
                if session.search(journal) < target:
                    raise BatchError("当前检索结果已不足原目标条数")
                session.prepare(target)
            titles = session.select(start, target, want)
            with TemporaryDirectory(dir=OUT) as folder:
                pending = Path(folder) / path.name
                session.download(pending)
                data, _ = read_download(pending, journal, want, set(), titles, allow_short=True)
                check_stop()
                pending.replace(path)
                data["gap_plan"] = locate_gap(start, titles, data["rows"])
                return data
        except (BatchError, BrowserError) as exc:
            session.guard()
            if attempt:
                raise IncompleteExport(f"第 {start} 页起，{str(exc)[:160]}，保留断点。") from exc
            log(f"第 {start} 页起重试一次。{str(exc)[:130]}")


def pending_file(journal):
    return OUT / f"CNKI-gap-{CM.safe(journal)}-补录.json"


def locate_gap(start, titles, rows):
    """按出现次数抵扣，保留缺失记录所在页、页内序号和题名。"""
    gap = len(titles) - len(rows)
    if not gap:
        return None
    present = Counter(title_key(row[1]) for row in rows)
    items = []
    for index, title in enumerate(titles):
        key = title_key(title)
        if present[key]:
            present[key] -= 1
        else:
            items.append([start + index // PER, index % PER + 1, title])
    # 题名差额与行数不符时不能推断具体漏项，只保留所在批次。
    return {"gap": gap, "items": items if len(items) == gap else []}


def mark_pending(journal, target, master, plan):
    CM.atomic_write(pending_file(journal), json.dumps(
        {"journal": journal, "target": target, "master": str(master),
         "batches": plan}, ensure_ascii=False))


def repair_plan(journal, target, gap):
    marker = pending_file(journal)
    try:
        if marker.exists():
            saved = json.loads(marker.read_text(encoding="utf8"))
            plan = saved.get("batches", {})
            if (saved["journal"] == journal and saved["target"] == target
                    and sum(b["gap"] for b in plan.values()) == gap):
                for key, batch in plan.items():
                    start = int(key)
                    items = batch["items"]
                    if not (1 <= start <= (target+PER-1)//PER and (start-1)*PER % LIMIT == 0
                            and 0 < batch["gap"] <= LIMIT and isinstance(items, list)
                            and (not items or len(items) == batch["gap"])
                            and all(start <= page < start + LIMIT//PER and 1 <= pos <= PER
                                    and isinstance(title, str) for page, pos, title in items)):
                        return {}
                return plan
        # 旧版本日志只有批次起始页。续跑时同一批可能被重复记录。
        history = OUT / "CNKI_异常记录.log"
        if history.exists():
            plan = {}
            pattern = re.compile(re.escape(f"《{journal}》 [缺行保存] ") +
                                 r"第 (\d+) 页起已保存 (\d+)/(\d+) 条，缺 (\d+) 条")
            for line in history.read_text(encoding="utf8").splitlines():
                match = pattern.search(line)
                if match:
                    start, count, want, missing = map(int, match.groups())
                    if (start >= 1 and (start-1)*PER % LIMIT == 0 and count + missing == want
                            and want == min(LIMIT, target-(start-1)*PER)):
                        plan[str(start)] = {"gap": missing, "items": []}
            if sum(b["gap"] for b in plan.values()) == gap:
                return plan
    except (ValueError, TypeError, KeyError, AttributeError, OSError):
        log("缺页记录无法使用，按目录核对。")
    return {}


def previous_gaps(names):
    """兼容旧版已列入完成名单的短表，只处理当前清单中有记录的刊名。"""
    result = {}
    try:
        with (OUT / "CNKI_运行统计.csv").open(encoding="utf-8-sig", newline="") as file:
            for row in csv.DictReader(file):
                name = row.get("刊名")
                if name not in names or not (row.get("状态") or "").startswith("完成"):
                    continue
                try:
                    target = int(row["目标条数"])
                    count = int(row["已核验条数"])
                except (TypeError, ValueError, KeyError):
                    continue
                if 0 < count < target <= CAP:
                    result[name] = (target, DST / f"CNKI_{CM.safe(name)}.xls")
                else:
                    result.pop(name, None)
    except FileNotFoundError:
        pass
    except (OSError, UnicodeError, csv.Error) as exc:
        log(f"无法读取旧统计，继续检查补录断点。{exc}")
    for name in names:
        marker = pending_file(name)
        if not marker.exists():
            continue
        try:
            saved = json.loads(marker.read_text(encoding="utf8"))
            path = Path(saved["master"]).resolve()
            target = int(saved["target"])
            if (saved["journal"] == name and 0 < target <= CAP
                    and path.is_relative_to(OUT.resolve()) and path.name == f"CNKI_{CM.safe(name)}.xls"):
                result[name] = (target, path)
        except (OSError, ValueError, TypeError, KeyError) as exc:
            log(f"《{name}》补录断点不可读。{exc}")
    return result


def supplement(session, journal, target, master):
    """按目录题名出现次数扣除已有行。只追加本次所选题名，不覆盖首轮记录。"""
    stats = session.stats
    stats.target = target
    data = CM.parse(master) if master.is_file() else None
    if not data:
        raise BatchError("未找到可读总表，保留补录任务")
    rows = data["rows"]
    validate(data, journal, len(rows), set())
    stats.verified = len(rows)
    stats.shortfall = max(0, target-len(rows))
    if not stats.shortfall:
        pending_file(journal).unlink(missing_ok=True)
        return
    plan = repair_plan(journal, target, stats.shortfall)
    mark_pending(journal, target, master, plan)
    fresh = bool(session.adv)
    if not fresh:
        session.connect()
    available = min(CAP, session.search(journal, fresh))
    if not available:
        raise BatchError("当前没有可供补录的题录")
    session.prepare(available)
    existing = Counter(title_key(r[1]) for r in rows)
    for offset in range(0, min(target, available), LIMIT):
        check_stop()
        start = offset // PER + 1
        batch = plan.get(str(start))
        if plan and not batch:
            continue
        items = batch["items"] if batch else []
        quota = batch["gap"] if batch else stats.shortfall
        current = session.clear(available)
        selected = []
        last = min(start + LIMIT // PER - 1, (min(target, available) + PER - 1) // PER)
        pages = list(range(start, last + 1))
        priority = sorted({page for page, _, _ in items if page <= last})
        outstanding = Counter(title_key(title) for _, _, title in items)
        if priority:
            log(f"《{journal}》优先补录第 {priority} 页，缺 {quota} 条。")
        else:
            log(f"《{journal}》核对第 {start} 至 {last} 页。")
        for page in priority + [n for n in pages if n not in priority]:
            check_stop()
            session.stage = f"补录核对第{page}页"
            session.goto(current, page, available, len(selected))
            current = page
            titles = session.ready(available, page, len(selected), expected_checked=[])["titles"]
            positions = []
            preferred = {pos-1 for number, pos, title in items if number == page
                         and pos <= len(titles) and title_key(titles[pos-1]) == title_key(title)}
            for pos in sorted(range(len(titles)), key=lambda i: i not in preferred):
                if len(selected) + len(positions) >= quota:
                    break
                if (page-1)*PER + pos >= target:
                    continue
                key = title_key(titles[pos])
                if items:
                    if outstanding[key]:
                        positions.append(pos)
                        outstanding[key] -= 1
                elif existing[key]:
                    existing[key] -= 1
                else:
                    positions.append(pos)
            positions.sort()
            session.pick_missing(available, page, titles, positions, len(selected))
            selected.extend(titles[pos] for pos in positions)
            if len(selected) == quota:
                break
        if not selected:
            continue
        with TemporaryDirectory(dir=OUT) as folder:
            path = Path(folder) / "补录.xls"
            session.download(path)
            extra, _ = read_download(path, journal, len(selected), set(), selected, allow_short=True)
        wanted = Counter(map(title_key, selected))
        additions = []
        for row in extra["rows"]:
            key = title_key(row[1])
            if wanted[key]:
                additions.append(row)
                wanted[key] -= 1
        if not additions:
            log(f"第 {start} 页起补录文件没有匹配的题名，保留原表。")
            continue
        check_stop()
        backup = master.with_suffix(".xls.before-repair.bak")
        if not backup.exists():
            shutil.copy2(master, backup)
        rows.extend(additions)
        CM.write_master(master, data, rows)
        stats.verified = len(rows)
        stats.shortfall = target - len(rows)
        if batch:
            batch["gap"] -= len(additions)
            if batch["gap"]:
                received = Counter(title_key(row[1]) for row in additions)
                remaining = []
                for item in items:
                    key = title_key(item[2])
                    if received[key]:
                        received[key] -= 1
                    else:
                        remaining.append(item)
                batch["items"] = remaining
            else:
                del plan[str(start)]
            mark_pending(journal, target, master, plan)
        log(f"《{journal}》补入 {len(additions)} 条，累计 {len(rows)}/{target}。")
        if not stats.shortfall:
            pending_file(journal).unlink(missing_ok=True)
            return


def export_journal(session, journal):
    fresh = bool(session.adv)
    if not fresh:
        session.connect()
    total = session.search(journal, fresh)
    target = min(total, CAP)
    session.stats.target = target
    if not target:
        raise MissingSource(f"《{journal}》检索返回 0 条题录")
    log(f"《{journal}》知网 {total} 条，本次目标 {target} 条。")
    head = session.prepare(target)
    name = CM.safe(journal)
    master = DST / f"CNKI_{name}.xls"
    checkpoint = OUT / f"CNKI-gap-{name}.json"
    stamp = [journal, total, hashlib.sha256("\n".join(head).encode()).hexdigest()]
    state = {"search": stamp, "parts": {}}
    if checkpoint.exists():
        try:
            saved = json.loads(checkpoint.read_text(encoding="utf-8"))
            if saved.get("search", [])[:1] == [journal] and isinstance(saved.get("parts"), dict):
                if saved["search"] != stamp:
                    log("目录变化，保留旧分件，按文件校验和及行数续跑。")
                saved["search"] = stamp
                state = saved
            else:
                log("检索总数、首页指纹或断点格式变化，保留旧分件，逐批检查行数及格式。")
        except (ValueError, AttributeError, TypeError):
            log("断点记录不可读，重新核对分件。")

    rows, parts = [], []
    state.pop("repeats", None)
    sizes = state.setdefault("batch_targets", {})
    if not isinstance(sizes, dict):
        sizes = state["batch_targets"] = {}
    locations = state.get("locations", {})
    if not isinstance(locations, dict):
        locations = {}
    state["locations"] = locations
    plan = {}
    session.stats.shortfall = 0
    for offset in range(0, target, LIMIT):
        check_stop()
        start = offset // PER + 1
        want = min(LIMIT, target - offset)
        path = OUT / f"CNKI-gap-{name}-p{start}.xls"
        data = None
        if path.is_file():
            try:
                saved_hash = state["parts"].get(path.name)
                if saved_hash and saved_hash != digest(path):
                    raise BatchError("分件校验和变化")
                data = CM.parse(path)
                count = len(data["rows"]) if data else 0
                if count != want and not (saved_hash and sizes.get(path.name) == want
                                          and 0 < count < want):
                    raise BatchError("原分件不符合本批条数")
                validate(data, journal, count, set())
                log(f"第 {start} 页起，复用 {count}/{want} 条。")
            except BatchError as exc:
                log(f"{exc}，重新下载。")
                data = None
        if not data:
            data = download_batch(session, journal, target, start, want, path)
        if len(data["rows"]) < want:
            hint = data.get("gap_plan") or locations.get(path.name)
            if not isinstance(hint, dict) or hint.get("gap") != want - len(data["rows"]):
                hint = {"gap": want - len(data["rows"]), "items": []}
            locations[path.name] = plan[str(start)] = hint
        else:
            locations.pop(path.name, None)
        state["parts"][path.name] = digest(path)
        sizes[path.name] = want
        CM.atomic_write(checkpoint, json.dumps(state, ensure_ascii=False))
        count = len(data["rows"])
        if count < want:
            session.stats.shortfall += want - count
            message = f"第 {start} 页起已保存 {count}/{want} 条，缺 {want-count} 条。"
            log(message)
            record_failure(journal, BatchError(message), "缺行保存")
        parts.append(path)
        rows.extend(data["rows"])
        session.stats.verified = len(rows)
        log(f"  p{start} 已保存，累计 {len(rows)}/{target} 条。")

    check_stop()
    if len(rows) + session.stats.shortfall != target:
        raise BatchError("累计行数不符，保留分件，未更新总表。")
    if master.exists():
        backup = master.with_suffix(".xls.bak")
        if not backup.exists():
            shutil.copy2(master, backup)
    CM.write_master(master, data, rows)
    if session.stats.shortfall:
        mark_pending(journal, target, master, plan)
    else:
        pending_file(journal).unlink(missing_ok=True)
    _save_done(journal)
    log(f"完成 {len(rows)} 条，总表保存在 {master}")
    for file in [*parts, checkpoint]:
        try:
            file.unlink(missing_ok=True)
        except OSError as exc:
            log(f"未清理 {file.name}，{exc}")


def run_queue(journals):
    """先遍历清单，再补短表、续跑首轮失败项。每项每轮至多处理一次。"""
    names = list(dict.fromkeys(j.strip() for j in journals if j.strip()))
    done = _load_done()
    gaps = previous_gaps(done.intersection(names))
    skipped = done.intersection(names) - gaps.keys()
    ok, fail, missing = set(skipped), set(), set()
    session = None
    paused = False
    with ExitStack() as stack:
        for phase in (1, 2):
            jobs = ([n for n in names if n not in done] if phase == 1 else
                    [n for n in names if n in gaps or n in fail])
            if not jobs:
                continue
            label = "首轮导出" if phase == 1 else "第二轮补录"
            log(f"{label}，共 {len(jobs)} 本。")
            for index, journal in enumerate(jobs, 1):
                check_stop()
                log(f"{label} [{index}/{len(jobs)}] 《{journal}》")
                stats = JournalStats(journal)
                status = "失败"
                try:
                    if session is None:
                        DST.mkdir(parents=True, exist_ok=True)
                        session = stack.enter_context(browser())
                    session.stats = stats
                    session.stage = "连接学校门户"
                    if journal in gaps:
                        supplement(session, journal, *gaps[journal])
                    else:
                        export_journal(session, journal)
                    if stats.shortfall:
                        gaps[journal] = (stats.target, DST / f"CNKI_{CM.safe(journal)}.xls")
                        status = "待补录" if phase == 1 else "补录后仍缺行"
                        if phase == 2:
                            fail.add(journal)
                            record_failure(journal, BatchError(f"仍缺 {stats.shortfall} 条，下次运行继续补录"), label)
                    else:
                        status = "完成"
                        gaps.pop(journal, None)
                        fail.discard(journal)
                        ok.add(journal)
                except MissingSource as exc:
                    if (stats.target or phase == 2 or (OUT / f"CNKI-gap-{CM.safe(journal)}.json").exists()
                            or pending_file(journal).exists()):
                        fail.add(journal)
                        record_failure(journal, exc)
                        log(f"《{journal}》来源未加载，保留断点。")
                    else:
                        try:
                            _save_done(journal, missing=True)
                        except OSError as error:
                            fail.add(journal)
                            log(f"《{journal}》未找到，写入完成名单失败。{error}")
                        else:
                            status = "未找到"
                            missing.add(journal)
                            log(f"《{journal}》未找到，已在完成名单中标注。")
                except (Stopped, KeyboardInterrupt):
                    status = "已停止"
                    raise
                except PauseQueue as exc:
                    status = "暂停"
                    paused = True
                    fail.add(journal)
                    record_failure(journal, exc, session.stage if session else "启动浏览器")
                    log(f"暂停队列，已保留进度。{exc}")
                    break
                except (BatchError, BrowserError, OSError) as exc:
                    fail.add(journal)
                    record_failure(journal, exc, session.stage if session else "启动浏览器")
                    log(f"《{journal}》未完成，继续下一本。{str(exc)[:160]}")
                    if isinstance(exc, BrowserError) and session is not None:
                        if isinstance(session.alert, PauseQueue):
                            status = "暂停"
                            paused = True
                            log(str(session.alert))
                            break
                        if session.page.is_closed():
                            try:
                                stack.close()
                            except BrowserError:
                                pass
                            session = None
                finally:
                    stats.record(status)
            if paused:
                break
    fail.update(gaps)
    success = len(ok) - len(skipped)
    attempted = success + len(fail)
    rate = f"{success / attempted:.1%}" if attempted else "无新任务"
    log(f"队列结束，完成 {success} 本，未完成 {len(fail)} 本，跳过 {len(skipped)} 本，"
        f"未找到 {len(missing)} 本，未运行 {len(names)-len(ok)-len(fail)-len(missing)} 本。本次导出成功率 {rate}。")
    if missing:
        log("未找到：" + "、".join(n for n in names if n in missing))
    if fail:
        log("未完成：" + "、".join(n for n in names if n in fail))
    return [n for n in names if n in ok], [n for n in names if n in fail]


def run(journal):
    ok, _ = run_queue([journal])
    return bool(ok)


def read_journal_list(path):
    names = []
    for line in Path(path).read_text(encoding="utf-8-sig").splitlines():
        name = re.sub(r"^\s*\d+\s*[.、)．]\s*", "", line).strip()
        if name and not name.startswith(("#", "=====")):
            names.append(name.removesuffix(NOT_FOUND).strip())
    return list(dict.fromkeys(names))


if __name__ == "__main__":
    try:
        journal = sys.argv[1] if len(sys.argv) > 1 else input("请输入文献来源（刊名）：")
        sys.exit(0 if run(journal) else 1)
    except (Stopped, KeyboardInterrupt):
        sys.exit(130)
