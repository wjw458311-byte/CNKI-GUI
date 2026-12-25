# -*- coding: utf-8 -*-
"""
CNKI 期刊题录 · 全自动 导出 + 核对 + 合并   (v2)
============================================
给一个「文献来源（刊名）」，剩下全自动：
  1. 知网高级检索 -> 文献来源 = 该刊（下拉点选）-> 读「共找到 N 条」
  2. 每页 50 条、每窗 500 条，一直导到 N 或 6000 条上限
  3. 去重合并 -> 行数 == N(或6000) 就收工；少了就分年比对、缺哪年补哪年
  4. 按发表时间 新->旧 排序，存 D:/浏览器下载/期刊下载/CNKI_<刊名>.xls，删临时分件

v2 新增：
  · 可被 CNKI_GUI.py（可视化窗口）调用；也可命令行  python cnki_all.py 刊名
  · 遇到知网「图片验证/滑块」-> 自动关浏览器、清理 Edge 缓存（保留登录态）-> 重开继续
  · 每遇到一次验证就放慢一点节奏，降低再被拦的概率
"""
import os, re, sys, shutil, time, json
from pathlib import Path
from collections import Counter
from playwright.sync_api import sync_playwright

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

JOURNAL = ""                      # ← 也可以只改这一行

BASE = Path(__file__).resolve().parent
def _find_edge():
    for c in (r"C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe",
              r"C:/Program Files/Microsoft/Edge/Application/msedge.exe",
              r"C:/Program Files/Google/Chrome/Application/chrome.exe",
              r"C:/Program Files (x86)/Google/Chrome/Application/chrome.exe"):
        if Path(c).exists():
            return c
    import shutil as _sh
    for nm in ("msedge", "chrome"):
        p = _sh.which(nm)
        if p:
            return p.replace("\\", "/")
    return r"C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe"


def _pick_out():
    """输出目录：环境变量 CNKI_OUT → 有 D:/浏览器下载 就用它 → 否则 ~/Downloads/CNKI下载"""
    env = os.environ.get("CNKI_OUT", "").strip()
    if env:
        return Path(env)
    for cand in (r"D:/python/CNKI", r"D:/浏览器下载"):
        d = Path(cand)
        if d.exists():
            return d
    return Path.home() / "Downloads" / "CNKI下载"


EXE = _find_edge()
UD = str(BASE / "edge_profile_copy")
OUT = _pick_out()


def _pick_dst():
    """总表目录：OUT 下最新的「期刊下载*」文件夹（带日期那个）；没有就用今天的日期新建 期刊下载_YYYYMMDD"""
    try:
        ds = sorted([x for x in OUT.glob("期刊下载_20*") if x.is_dir()], key=lambda x: x.name, reverse=True)
        if ds:
            return ds[0]
    except Exception:
        pass
    return OUT / ("期刊下载_" + time.strftime("%Y%m%d"))


DST = _pick_dst()
CAP = 6000
RECOVER_WAIT = 300   # 碰到验证：关浏览器→等5分钟→从学校 VPN 重来
PER = 50
ADV = "https://kns.cnki.net/kns8s/AdvSearch"

sys.path.insert(0, str(BASE))
import cnki_merge as CM

# ------------------------------------------------------------ 运行状态（GUI 会用到）
PAGE = None          # 当前 playwright 页
CTX = None           # 当前 browser context
PW = None            # sync_playwright 实例
STOP = False         # GUI 点「停止」时置 True
LOG = None           # GUI 会把日志函数挂到这里；None 则 print
SLOW = 1.0           # 节奏倍率（遇到验证后自动放大）
VERIFY_COUNT = 0

VERIFY_WORDS = ("拖动下方拼图完成验证", "安全验证", "请完成验证", "点击完成验证", "滑块验证", "完成验证后即可继续")

CACHE_DIRS = [
    "Profile 1/Cache", "Profile 1/Code Cache", "Profile 1/GPUCache",
    "Profile 1/DawnGraphiteCache", "Profile 1/DawnWebGPUCache",
    "Profile 1/Service Worker", "Profile 1/Session Storage",
    "GPUCache", "ShaderCache", "GPUPersistentCache", "Crashpad",
]


class NeedVerify(BaseException):
    """页面出现图片验证/滑块 —— 要清缓存重来"""


class Stopped(BaseException):
    """用户点了停止"""


def log(msg):
    if LOG is not None:
        try: LOG(str(msg))
        except Exception: pass
    else:
        print(msg, flush=True)


def _body(limit=None, timeout=3000):
    try:
        t = PAGE.inner_text("body", timeout=timeout) or ""
    except Exception:
        return ""
    return t[:limit] if limit else t


VERIFY_JS = """() => {
    const _t = document.body ? (document.body.innerText || "") : "";
    if (_t.indexOf("请完成安全验证") >= 0 || _t.indexOf("请依次点击") >= 0) return true;
    const tEls = [...document.querySelectorAll('div,span,p,h1,h2,h3,h4,label,b,strong')].filter(e => e.children.length === 0 && /请完成安全验证|请依次点击/.test(e.textContent || ''));
    for (const e of tEls) {
        const r = e.getBoundingClientRect();
        if (r.width > 0 && r.height > 0 && r.bottom > 0 && r.top < window.innerHeight) return true;
    }
    const e = document.querySelector('#tCaptchaDyMainWrap') || document.querySelector('.tencent-captcha-dy__warp');
    if (e) {
        const r = e.getBoundingClientRect();
        if (r.width > 50 && r.height > 50 && r.bottom > 0 && r.top < window.innerHeight) return true;
    }
    const f = document.querySelector('iframe[src*="aptcha"], iframe[src*="captcha"]');
    if (f) { const r = f.getBoundingClientRect(); if (r.width > 50 && r.height > 50 && r.bottom > 0 && r.top < window.innerHeight) return true; }
    return false;
}"""


def _lv_raw(pg):
    try:
        if pg.evaluate(VERIFY_JS):
            return True
    except Exception:
        pass
    try:
        for fr in pg.frames:
            if fr == pg.main_frame:
                continue
            try:
                if fr.evaluate(VERIFY_JS):
                    return True
            except Exception:
                pass
    except Exception:
        pass
    try:
        from urllib.parse import urlsplit
        path = urlsplit(pg.url or "").path.lower()
        if ("/verify" in path) or ("/captcha" in path):
            return True
    except Exception:
        pass
    return False


LAST_VERIFY_PAGE = None
_CUR_JOURNAL = None       # 当前在跑的刊名（来自你给的清单）；合并时用它当表名+统一来源列
_LAST_TOTAL = None


def looks_like_verify(page=None):
    """知网图片验证真的弹出来了（滑块 / 点选文字）。传 page 可查任意页（比如导出页 ep）。"""
    global LAST_VERIFY_PAGE
    pg = page or PAGE
    r = _lv_raw(pg)
    if r:
        LAST_VERIFY_PAGE = pg
    return r


def check_stop():
    if STOP:
        raise Stopped()



# ------------------------------------------------------------ 清缓存 / 重开
def clear_cache(reason=""):
    """关掉浏览器 → 删掉 Edge 的缓存目录（不动 Cookies 登录态）→ 稍后重开"""
    global CTX, PAGE
    try:
        if CTX is not None:
            CTX.close()
    except Exception:
        pass
    CTX = None; PAGE = None
    n = 0; freed = 0
    for rel in CACHE_DIRS:
        p = Path(UD) / rel
        if p.exists():
            try:
                for root, dirs, files in os.walk(p):
                    for f in files:
                        try: freed += os.path.getsize(os.path.join(root, f))
                        except Exception: pass
                shutil.rmtree(p, ignore_errors=True)
                n += 1
            except Exception:
                pass
    log("   🧹 已清理浏览器缓存：%d 个缓存目录，%d MB%s" % (n, freed // 1048576, ("  （原因：%s）" % reason) if reason else ""))
    time.sleep(1.0)


def boot():
    global CTX, PAGE
    CTX = PW.chromium.launch_persistent_context(
        UD, executable_path=EXE, headless=False, locale="zh-CN",
        viewport={"width": 1400, "height": 900}, accept_downloads=True)
    PAGE = CTX.pages[0] if CTX.pages else CTX.new_page()
    try:
        CTX.on("page", lambda pg: _accept_dialogs(pg))
    except Exception:
        pass
    for _pg in CTX.pages:
        _accept_dialogs(_pg)


def call(fn, *args):
    """调 fn(*args)；蹦出图片验证 → 关浏览器、等5分钟、从学校 VPN 重来"""
    global VERIFY_COUNT, SLOW, _VPN_ADV_URL
    for k in range(10):
        check_stop()
        try:
            return fn(*args)
        except NeedVerify:
            VERIFY_COUNT += 1
            log("   ⚠ 知网弹了图片验证（第 %d 次）→ 按约定：关浏览器，等 5 分钟，再从学校 VPN 重新进" % VERIFY_COUNT)
            clear_cache("图片验证")
            boot()
            _VPN_ADV_URL = None
            log("   ⏳ 等 %d 分钟…（期间可点停止）" % (RECOVER_WAIT // 60))
            for _ in range(RECOVER_WAIT):
                check_stop()
                time.sleep(1)
            log("   ⏰ 5 分钟到 → 重新走学校 VPN → CNKI 高级检索")
            try:
                ensure_vpn()
            except Stopped:
                raise
            except Exception as e:
                log("   VPN 重登出错: %s" % str(e)[:100])
            continue
    raise RuntimeError("连续遇到图片验证 %d 次，先停一下，过几分钟再试" % VERIFY_COUNT)


def safe(s):
    return re.sub(r'[\\/:*?"<>|]', "_", s)


# ------------------------------------------------------------ 检索
# ------------------------------------------------------------ 学校 WebVPN 登录（免验证码）
VPN_HOME = "https://vpn2.qhnu.edu.cn/"
_VPN_ADV_URL = None


def _vpn_creds():
    try:
        t = (BASE / "key.txt").read_text(encoding="utf-8", errors="ignore")
    except Exception:
        return None, None
    m1 = re.search(r"(?:用户名|账号|学号)\s*[：:]\s*(\S+)", t)
    m2 = re.search(r"密码\s*[：:]\s*(\S+)", t)
    if m1 and m2:
        return m1.group(1), m2.group(1)
    return None, None


def _wait_newpage(before, timeout=15):
    end = time.time() + timeout
    while time.time() < end:
        for pg in CTX.pages:
            if pg not in before and not pg.is_closed():
                try: pg.wait_for_load_state("domcontentloaded", timeout=15000)
                except Exception: pass
                return pg
        PAGE.wait_for_timeout(400)
    return None


def ensure_vpn():
    """登录学校 WebVPN → 点「CNKI中国知网」→ 点「高级检索」→ 把 ADV 换成经 VPN 的高级检索地址。
    学号/密码从 key.txt 读；登录态存在 edge_profile_copy 里，过期才需要重新填。"""
    global _VPN_ADV_URL, PAGE
    if _VPN_ADV_URL:
        return True
    try:
        PAGE.goto(VPN_HOME + "login", wait_until="domcontentloaded", timeout=60000)
    except Exception as e:
        log("   VPN 登录页打不开: %s" % str(e)[:80]); return False
    PAGE.wait_for_timeout(2000)
    if PAGE.locator("input[name=password]").count() or ("登录" in (PAGE.title() or "")):
        try:
            cas = PAGE.get_by_text("CAS统一身份认证登录")
            if cas.count():
                cas.first.click(); PAGE.wait_for_timeout(2500)
        except Exception: pass
        if PAGE.locator("#username").count():
            u, pv = _vpn_creds()
            if not u or not pv:
                log("   key.txt 里没找到 用户名/密码（要写成 用户名：xxx / 密码：xxx）→ 没法自动登录")
                return False
            try:
                PAGE.fill("#username", u)
                PAGE.fill("#password", pv)
                PAGE.get_by_role("button", name="登录").first.click()
            except Exception as e:
                log("   填学号密码出错: %s" % str(e)[:80]); return False
            for _ in range(30):
                PAGE.wait_for_timeout(1000)
                if PAGE.get_by_role("link", name=re.compile("CNKI", re.I)).count():
                    break
    try:
        link = PAGE.get_by_role("link", name=re.compile("CNKI", re.I)).first
        if not link.count():
            log("   （VPN 门户上没找到 CNKI 链接，可能还没登录成功）"); return False
        before = list(CTX.pages)
        link.click()
        cn = _wait_newpage(before, 15) or PAGE
        cn.wait_for_timeout(3000)
    except Exception as e:
        log("   点 CNKI 链接出错: %s" % str(e)[:80]); return False
    try:
        adv = None
        for _ in range(30):
            loc = cn.locator("a").filter(has_text="高级检索")
            if loc.count(): adv = loc.first; break
            cn.wait_for_timeout(500)
        if adv is None:
            log("   知网页面上没找到 高级检索 链接"); return False
        before2 = list(CTX.pages)
        adv.click()
        pg2 = _wait_newpage(before2, 12) or cn
        pg2.wait_for_timeout(2500)
    except Exception as e:
        log("   点 高级检索 出错: %s" % str(e)[:80]); return False
    _VPN_ADV_URL = pg2.url
    PAGE = pg2
    globals()["ADV"] = pg2.url
    log("   ✅ 学校 WebVPN 已登录，经 VPN 进入 CNKI 高级检索")
    return True


def do_search(journal, year=None):
    check_stop()
    PAGE.goto(ADV, wait_until="domcontentloaded", timeout=60000)
    PAGE.wait_for_selector("input.btn-search", timeout=40000)
    PAGE.wait_for_timeout(int(800 * SLOW))
    box = PAGE.locator("div.input-box:has(span[data-value='LY']) input[type=text]").first
    box.click(); box.type(journal, delay=60)
    PAGE.wait_for_timeout(2500)
    PAGE.evaluate("(j)=>{const els=[...document.querySelectorAll('label')].filter(e=>e.offsetParent!==null && e.textContent.trim()===j); if(els.length) els[0].click();}", journal)
    PAGE.wait_for_timeout(600)
    if year:
        PAGE.evaluate("(y)=>{const a=document.getElementById('datebox0'),b=document.getElementById('datebox1'); if(a&&b){a.value=y+'-01-01'; b.value=y+'-12-31'; a.dispatchEvent(new Event('input',{bubbles:true})); b.dispatchEvent(new Event('input',{bubbles:true}));}}", str(year))
    PAGE.evaluate("()=>{const b=document.querySelector('input.btn-search'); if(b) b.click();}")
    for _ in range(40):
        check_stop()
        if looks_like_verify():
            raise NeedVerify()
        if PAGE.locator("#selectCheckAll1").count():
            break
        if "暂无数据" in _body()[:2000]:
            return 0
        PAGE.wait_for_timeout(1000)
    t = _body()
    m = re.search(r"共找到\s*([0-9,]+)\s*条", t)
    val = int(m.group(1).replace(",", "")) if m else 0
    if val:
        globals()["_LAST_TOTAL"] = val
    return val


def set_per50():
    for _ in range(5):
        try:
            PAGE.locator("#perPageDiv .sort-default").click(timeout=5000); PAGE.wait_for_timeout(400)
            PAGE.locator("#perPageDiv .sort-list li[data-val='50'] a").first.click(timeout=3000)
            break
        except Exception:
            PAGE.wait_for_timeout(500)
    PAGE.wait_for_timeout(2000)


def clear_sel():
    for _ in range(3):
        try:
            if PAGE.inner_text("#selectCount", timeout=2000).strip() == "0":
                return
        except Exception:
            pass
        cl = PAGE.locator("a[href*='filenameClear']")
        if cl.count():
            cl.first.click()
        PAGE.wait_for_timeout(700)


def curpage():
    try:
        return int(PAGE.input_value("#curPageHid", timeout=2000))
    except Exception:
        return -1


def goto_page(target):
    for _ in range(90):
        check_stop()
        c = curpage()
        if c == target:
            return True
        if looks_like_verify():
            raise NeedVerify()
        vals = PAGE.eval_on_selector_all("div.pagesnums a[data-curpage]",
            "els=>els.filter(e=>e.offsetParent!==null).map(e=>+e.getAttribute('data-curpage'))")
        vals = [v for v in vals if v]
        cand = max([v for v in vals if v <= target], default=None)
        ok = False
        if cand and cand != c:
            ok = PAGE.evaluate("(v)=>{const as=[...document.querySelectorAll('div.pagesnums a[data-curpage]')].filter(a=>a.offsetParent!==null && a.getAttribute('data-curpage')==String(v)); if(as.length){as[0].click(); return true;} return false;}", cand)
        if not ok:
            ok = PAGE.evaluate("()=>{const e=document.querySelector('#PageNext'); if(e){e.click(); return true;} return false;}")
        PAGE.wait_for_timeout(int(1200 * SLOW))
    return False


def select_upto(want):
    cnt = 0
    for _ in range(40):
        check_stop()
        if looks_like_verify():
            raise NeedVerify()
        PAGE.evaluate("document.querySelectorAll('input.cbItem').forEach(c=>{ if(!c.checked) c.click(); })")
        PAGE.wait_for_timeout(600)
        if looks_like_verify():
            raise NeedVerify()
        try:
            cnt = int(PAGE.inner_text("#selectCount", timeout=3000) or 0)
        except Exception:
            cnt = 0
        if cnt >= want:
            return cnt
        if PAGE.locator("#PageNext").count() == 0:
            return cnt
        PAGE.evaluate("()=>{const e=document.querySelector('#PageNext'); if(e) e.click();}")
        PAGE.wait_for_timeout(int(1200 * SLOW))
    return cnt


def _accept_dialogs(pg):
    """页面弹 confirm/alert（导出时偶尔有）→ 自动点确定"""
    try:
        pg.on("dialog", lambda d: (log("      （自动确认弹窗：%s）" % str(d.message)[:40]), d.accept()))
    except Exception:
        pass


def _new_page(before, timeout=20):
    """等 '新开页' 或 '原页跳转' 到文献管理中心。返回 page 或 None"""
    end = time.time() + timeout
    while time.time() < end:
        check_stop()
        for pg in CTX.pages:
            if pg not in before:
                try: pg.wait_for_load_state("domcontentloaded", timeout=15000)
                except Exception: pass
                return pg
        u = (PAGE.url or "").lower()
        if ("export" in u) or ("manage" in u):
            return PAGE
        try: PAGE.wait_for_timeout(500)
        except Exception: time.sleep(0.5)
    return None


def _open_export():
    """打开导出页：先看有没有已开的文献管理中心页；否则 JS 直点「自定义」，再 hover 菜单"""
    for pg in list(CTX.pages):
        try:
            if "/dm8/manage/export" in (pg.url or ""):
                try: pg.bring_to_front()
                except Exception: pass
                return pg
        except Exception:
            pass
    before = list(CTX.pages)
    try:
        clicked = PAGE.evaluate("""() => {const a=document.querySelector("a[exporttype='selfDefine']"); if(a){ a.click(); return true; } return false; }""")
        if clicked:
            pg = _new_page(before, 20)
            if pg is not None:
                _accept_dialogs(pg)
                return pg
    except Exception:
        pass
    for k in range(3):
        check_stop()
        try:
            PAGE.locator("a:has-text('导出与分析'):visible").first.hover(timeout=5000)
            PAGE.wait_for_timeout(600)
            PAGE.locator("a:has-text('导出文献'):visible").first.hover(timeout=5000)
            PAGE.wait_for_timeout(600)
        except Exception:
            pass
        try:
            PAGE.locator("a[exporttype='selfDefine']:visible").first.click(timeout=5000)
        except Exception:
            try:
                PAGE.evaluate("""() => {const a=document.querySelector("a[exporttype='selfDefine']"); if(a) a.click();}""")
            except Exception:
                pass
        pg = _new_page(before, 12)
        if pg is not None:
            _accept_dialogs(pg)
            return pg
        log("      (导出菜单第 %d 次没打开，重试)" % (k + 1))
    return None


def export_xls(path):
    """导出当前已选的文献 → path。菜单/新页面/字段/下载 全程兜底，不用人管。"""
    ep = _open_export()
    if ep is None:
        log("      ✗ 打不开导出页（导出菜单没有反应）")
        return False
    same_page = (ep is PAGE)
    ok = False
    try:
        if looks_like_verify(ep):
            raise NeedVerify()
        reached = False
        for _ in range(40):
            check_stop()
            if looks_like_verify(ep):
                raise NeedVerify()
            if ep.locator("input[name='newdefine_selfFiledList']").count() > 0:
                reached = True; break
            try: ep.wait_for_timeout(500)
            except Exception: pass
        if not reached:
            try: _t = ep.inner_text("body", timeout=2000)[:200].replace("\n", " | ")
            except Exception: _t = ""
            log("      ✗ 导出页没出现字段列表（可能卡在登录/验证） %s" % _t)
            return False
        chk = "els=>els.filter(e=>e.checked).length"
        for _ in range(8):
            n = ep.eval_on_selector_all("input[name='newdefine_selfFiledList']", chk)
            if n >= 13: break
            try: ep.locator("a[onclick*='checkAllFields']").first.click(timeout=3000)
            except Exception: pass
            try: ep.wait_for_timeout(600)
            except Exception: pass
        n = ep.eval_on_selector_all("input[name='newdefine_selfFiledList']", chk)
        if n < 13:
            try:
                ep.evaluate("""() => {document.querySelectorAll("input[name='newdefine_selfFiledList']").forEach(c=>{ if(!c.checked) c.click(); });}""")
                ep.wait_for_timeout(600)
            except Exception: pass
            n = ep.eval_on_selector_all("input[name='newdefine_selfFiledList']", chk)
        if n < 13:
            log("      ✗ 字段只勾了 %d 个，放弃这次" % n)
            return False
        for k in range(5):
            check_stop()
            if looks_like_verify(ep):
                raise NeedVerify()
            try:
                with ep.expect_download(timeout=8000) as dl:
                    ep.evaluate("""() => {const b=document.querySelector('#litoexcel'); if(b) b.click();}""")
                dl.value.save_as(str(path))
                ok = True; break
            except Exception:
                try: ep.wait_for_timeout(300)
                except Exception: pass
                if looks_like_verify(ep):
                    raise NeedVerify()
                log("      (点 xls 没接到下载，第 %d 次，再来)" % (k + 1))
                try: ep.wait_for_timeout(1200)
                except Exception: pass
    finally:
        if (not same_page) and (ok or ep is not LAST_VERIFY_PAGE):
            try: ep.close()
            except Exception: pass
    return ok


def export_window(journal, start, reuse=False):
    out = OUT / ("CNKI-gap-%s-p%d.xls" % (safe(journal), start))
    if out.exists():
        return "已有"
    for k in range(3):
        check_stop()
        try:
            if reuse and _LAST_TOTAL:
                t = _LAST_TOTAL      # 沿用当前检索结果页：不重新检索
                set_per50()
            else:
                t = do_search(journal)
                if t == 0:
                    return "无数据"
                set_per50()
            clear_sel()
            if not goto_page(start):
                continue
            want = min(500, max(0, t - (start - 1) * PER))
            cnt = select_upto(want)
            if cnt == 0:
                continue
            if export_xls(out):
                return "OK %d条" % cnt
        except NeedVerify:
            raise
        except Exception as e:
            log("      (重试 %d: %s)" % (k + 1, str(e)[:60]))
    return "失败"


def export_year(journal, year):
    out = OUT / ("CNKI-gap-%s-%s.xls" % (safe(journal), year))
    if out.exists():
        return "已有"
    for k in range(3):
        check_stop()
        try:
            t = do_search(journal, year=year)
            if t == 0:
                return "无数据"
            set_per50(); clear_sel()
            cnt = select_upto(t)
            if cnt == 0:
                continue
            if export_xls(out):
                return "OK %d/%d" % (cnt, t)
        except NeedVerify:
            raise
        except Exception as e:
            log("      (重试 %d: %s)" % (k + 1, str(e)[:60]))
    return "失败"


def fetch_list(journal, target):
    t = do_search(journal)
    if t == 0:
        return []
    set_per50()
    rows = []
    n = 0
    while n < target:
        check_stop()
        if looks_like_verify():
            raise NeedVerify()
        trs = PAGE.locator("table.result-table-list tbody tr")
        c = trs.count()
        for i in range(c):
            tr = trs.nth(i)
            try:
                ti = tr.locator("td.name a").first.inner_text().strip()
                dt = tr.locator("td.date").first.inner_text().strip()
            except Exception:
                continue
            rows.append((ti, dt))
        n += c
        log("      已抓 %d / %d" % (n, target))
        if n >= target:
            break
        if PAGE.locator("#PageNext").count() == 0:
            break
        PAGE.evaluate("()=>{const e=document.querySelector('#PageNext'); if(e) e.click();}")
        PAGE.wait_for_timeout(1100)
    return rows


# ------------------------------------------------------------ 合并 / 排序
def merge_out(keep=False):
    """把 OUT 里的分件并进总表。keep=True → 分件留着。
    归组 / 总表名 / 「文献来源」列 一律用当前这本刊的刊名 _CUR_JOURNAL（即你清单里的写法）：
    旧名（教育研究通讯、紫光阁…）的行也并回本表，并把来源列改成现名。"""
    files = [f for f in sorted(os.listdir(OUT)) if f.upper().startswith("CNKI-") and f.lower().endswith(".xls")]
    groups = {}
    for f in files:
        d = CM.parse(str(OUT / f))
        if not d:
            continue
        c = _CUR_JOURNAL or CM.canon_of(d["rows"])
        groups.setdefault(c, []).append({"file": f, "rows": d["rows"], "prefix": d["prefix"], "suffix": d["suffix"]})
    res = []
    for canon in sorted(groups):
        items = groups[canon]
        master = DST / ("CNKI_%s.xls" % canon)
        seen = set(); outrows = []

        def _add(r):
            r = list(r)
            if len(r) > 4:
                r[4] = canon
            k = CM.keyof(r)
            if k not in seen:
                seen.add(k); outrows.append(r)

        if master.exists():
            m = CM.parse(str(master))
            if m:
                for r in m["rows"]:
                    _add(r)
        raw = 0
        for it in items:
            raw += len(it["rows"])
            for r in it["rows"]:
                _add(r)
        body = items[0]["prefix"] + chr(10)
        body += chr(10).join("<tr><td>" + "</td><td>".join(CM.esc(c) for c in r) + "</td></tr>" for r in outrows)
        body += chr(10) + items[0]["suffix"]
        master.write_text(body, encoding="utf-8")
        if not keep:
            for it in items:
                try: os.remove(OUT / it["file"])
                except Exception: pass
        res.append((canon, len(items), raw, len(outrows)))
    return res


def sort_master(master):
    s = Path(master).read_text(encoding="utf-8")
    ms = list(re.finditer(r"<tr[^>]*>[\s\S]*?</tr>", s))
    if len(ms) < 2:
        return 0
    head, tail = s[:ms[0].start()], s[ms[-1].end():]
    rows = [x.group(0) for x in ms[1:]]
    def dt(r):
        tds = re.findall(r"<td[^>]*>([\s\S]*?)</td>", r)
        return tds[7].strip() if len(tds) > 7 else ""
    dated = [(dt(r), i, r) for i, r in enumerate(rows)]
    dated.sort(key=lambda x: (x[0], -x[1]), reverse=True)
    Path(master).write_text(head + ms[0].group(0) + chr(10) + chr(10).join(x[2] for x in dated) + chr(10) + tail, encoding="utf-8")
    return len(rows)


# ------------------------------------------------------------ 主流程
def run(journal=None):
    """整个流程入口：GUI 和命令行都调这个"""
    global PW, STOP, VERIFY_COUNT, SLOW, _VPN_ADV_URL, _CUR_JOURNAL
    STOP = False; VERIFY_COUNT = 0; SLOW = 1.0
    _VPN_ADV_URL = None      # 每本刊都重新走一遍 门户→CNKI→高级检索，拿当次的 VPN 地址（带 captchaId 那种 URL 换个上下文会失效）
    j = (journal or JOURNAL).strip()
    if not j:
        j = input("请输入文献来源（刊名）：").strip()
    if not j:
        return
    _CUR_JOURNAL = j
    log("== 刊名：%s ==" % j)
    OUT.mkdir(exist_ok=True); DST.mkdir(exist_ok=True)
    with sync_playwright() as pw:
        PW = pw
        boot()
        try:
            try:
                ensure_vpn()
            except Stopped:
                raise
            except Exception as e:
                log("   VPN 登录流程出错: %s" % str(e)[:100])
            total = call(do_search, j)
            log("知网总数：%d" % total)
            if total == 0:
                log("查不到这个刊（或者被限流），先停。")
                return
            target = min(total, CAP)
            log("目标：%d 条%s" % (target, ("（知网共 %d，超 6000 上限只取前 6000）" % total) if total > CAP else ""))
            pages = (target + PER - 1) // PER
            _have = list(OUT.glob("CNKI-gap-%s-*.xls" % safe(j)))
            if _have:
                log("发现上次留下的 %d 个分件 → 跳过已有的窗口，接着补剩下的" % len(_have))
            _done = 0
            _mf = DST / ("CNKI_%s.xls" % safe(j))
            if (not _have) and _mf.exists():
                try: _done = len(CM.parse(str(_mf))["rows"])
                except Exception: _done = 0
                if _done >= target:
                    log("这刊的总表已经齐了（%d 条）→ 无需再跑" % _done)
                    return
                if _done:
                    log("总表里已有 %d 条（上次的半成品）→ 跳过它已覆盖的前 %d 个窗口" % (_done, _done // 500))
            _reuse = False
            for st in range(1, pages + 1, 10):
                if _done and (st - 1) * PER + 500 <= _done:
                    log("  窗口 p%-3d 已有（总表里已含）跳过" % st)
                    continue
                r = call(export_window, j, st, _reuse)
                log("  窗口 p%-3d %s" % (st, r))
                if str(r).startswith("OK"):
                    _reuse = True    # 下一窗口接着用同一张检索结果页（不重新检索）
                elif _reuse and not (str(r).startswith("OK") or r == "已有"):
                    _reuse = False
            res = call(merge_out, True)
            if not res:
                log("没有可合并的文件"); return
            canon, nf, raw, n = res[0]
            master = DST / ("CNKI_%s.xls" % canon)
            log("合并：%s  文件%d 原始%d → 去重后 %d（目标 %d）" % (canon, nf, raw, n, target))
            for rnd in range(3):
                if n >= target:
                    break
                log("→ 还差 %d 条，抓知网列表分年比对…" % (target - n))
                lst = call(fetch_list, j, target)
                rows = CM.parse(str(master))["rows"]
                my = Counter((c[7] or "")[:4] for c in rows)
                cy = Counter((r[1] or "")[:4] for r in lst)
                miss = sorted(y for y, v in cy.items() if v > my.get(y, 0))
                log("   缺的年份：" + (", ".join("%s(知网%d/我们%d)" % (y, cy[y], my.get(y, 0)) for y in miss) or "无"))
                if not miss:
                    break
                for y in miss:
                    r = call(export_year, j, y)
                    log("   年 %s → %s" % (y, r))
                if not merge_out(True):
                    break
                n = len(CM.parse(str(master))["rows"])
                log("   补后：%d 条（目标 %d）" % (n, target))
            sort_master(master)
            rows = CM.parse(str(master))["rows"]
            if len(rows) >= target:
                for _f in list(OUT.glob("CNKI-gap-%s-*.xls" % safe(j))):
                    try: os.remove(_f)
                    except Exception: pass
                log("分件已清理（已全部完成）")
            else:
                log("⚠ 还没完成：分件都留着，下次输入同一刊名会接着跑，不会重下")
            dates = sorted((c[7] or "")[:10] for c in rows if c[7])
            log("")
            log("===== 完成 =====")
            log("总表：%s" % master)
            log("行数：%d （目标 %d）  时间：%s → %s" % (len(rows), target, dates[0], dates[-1]))
            log("列数检查：" + ("OK 18列" if all(len(c) == 18 for c in rows[:200]) else "有异常，请检查"))
            if len(rows) < target:
                log("⚠ 还不够 %d 条，可能缺年、或该年超过 500 条（知网单次勾选上限）→ 看上面「缺的年份」" % target)
            if VERIFY_COUNT:
                log("（本次共遇到 %d 次图片验证，均已自动清缓存绕过）" % VERIFY_COUNT)
        finally:
            try:
                if CTX is not None:
                    CTX.close()
            except Exception:
                pass


def run_queue(journals):
    """批量：按清单一本本跑；一本出错跳过继续下一本；点了停止就停。返回 (成功清单, 失败清单)"""
    ok = []; fail = []
    n = len(journals)
    for k, j in enumerate(journals, 1):
        if STOP:
            log("已停止（队列停在第 %d/%d 本：%s）" % (k, n, j)); break
        log("")
        log("################  第 %d/%d 本：%s  ################" % (k, n, j))
        try:
            run(j)
            ok.append(j)
        except Stopped:
            log("已停止（队列停在第 %d/%d 本：%s）" % (k, n, j)); break
        except Exception as e:
            log("✗ 这本出错了：%s —— %s；跳过，接着下一本" % (j, str(e)[:150]))
            fail.append(j)
    log("")
    log("===== 批量结束：成功 %d，失败 %d，共 %d =====" % (len(ok), len(fail), n))
    if fail:
        log("失败的： " + "、".join(fail))
    return ok, fail


def read_journal_list(path):
    """读刊名清单 txt：一行一本；会去掉行首的 '1.' '1、' 之类编号，跳过空行/# 注释/==== 行"""
    names = []
    for ln in open(path, encoding="utf-8", errors="ignore").read().splitlines():
        t = re.sub(r"^\s*\d+\s*[\.、\)．]\s*", "", ln.strip()).strip()
        if not t or t.startswith("#") or t.startswith("====="):
            continue
        names.append(t)
    return names


def main():
    j = (sys.argv[1].strip() if len(sys.argv) > 1 else JOURNAL.strip())
    try:
        run(j)
    except Stopped:
        print("已停止。", flush=True)


if __name__ == "__main__":
    main()
