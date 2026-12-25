# -*- coding: utf-8 -*-
"""
CNKI 期刊题录 · 青海师大 WebVPN 导出 + 核对 + 合并
=======================================
在脚本打开的 Chrome 中完成 WebVPN 登录和知网验证后，按刊名自动处理：

  1. 打开知网高级检索 -> 文献来源直接填完整刊名 -> 读「共找到 N 条」
  2. 每页 50 条、每窗 500 条，一直导到 N 或 6000 条上限
  3. 逐批核对导出条数，完成后去重合并
  4. 按发表时间 新->旧 排序，存为 E:/西藏研究/民族研究/CNKI_<刊名>.xls，并删掉临时分件

用法（任选其一）：
   · 改下面 JOURNAL 一行，然后双击  一键导出.bat
   · python cnki_all.py 国际新闻界
   · python cnki_all.py 民族研究 --existing-chrome （连接当前 Chrome）
   · python cnki_all.py 世界经济 --locate-only （停在检索结果页）
   · python cnki_all.py        （运行后提示你输入刊名）
"""
import argparse
import os, re, sys, time
from pathlib import Path
from contextlib import ExitStack
from tempfile import TemporaryDirectory
from urllib.parse import urlsplit

from playwright.sync_api import Error as PlaywrightError, TimeoutError as PlaywrightTimeout, expect, sync_playwright

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

JOURNAL = ""                      # ← 只改这一行：文献来源（刊名）

BASE = Path(__file__).resolve().parent
UD = BASE / "chrome_cnki_profile"
OUT = Path(r"E:\西藏研究")        # 导出文件放这里
DST = OUT / "期刊下载"              # 总表放这里
CAP = 6000                         # 知网一次检索最多翻到 6000 条
PER = 50                           # 每页 50 条
BATCH = 500                        # 每批最多 500 条
EXPORT_COLUMNS = 18
VPN_HOME = "https://vpn2.qhnu.edu.cn/"
VPN_LOGIN = VPN_HOME + "login"
LOGIN_TIMEOUT = 10 * 60 * 1000

CNKI_CARD = re.compile(r"CNKI\s*中国知网", re.I)
ADVANCED_LINK = re.compile("高级检索")
SEARCH_BUTTON = re.compile(r"^\s*检\s*索\s*$")
SEARCH_TOTAL = re.compile(r"共找到\s*([0-9,，]+)\s*条")
SEARCH_VERIFICATION = re.compile(r"拖动下方拼图完成验证|请完成安全验证|请进行滑块验证")
PAGE_COUNTER = re.compile(r"^\s*(\d+)\s*/\s*\d+\s*$")
EXPORT_FIELD_LABEL = re.compile(
    r"^\s*(?:SrcDatabase|Title|Author|Organ|Source|Keyword|Summary|PubTime|"
    r"FirstDuty|Fund|Year|Volume|Period|PageCount|CLC|ISSN|URL|DOI)\s*[-－–—]",
    re.I,
)

sys.path.insert(0, str(BASE))
import cnki_merge as CM


def safe(s):
    return re.sub(r'[\\/:*?"<>|]', "_", s)


# ---------------------------------------------------------------- 检索
class SessionError(RuntimeError):
    """当前浏览器会话需要用户操作。"""


def vpn_login_page(url):
    path = urlsplit(url).path.rstrip("/")
    return path == "/login" or path.endswith("/authserver/login")


def webvpn_page(page):
    url = urlsplit(page.url)
    return url.scheme == "https" and url.netloc == urlsplit(VPN_HOME).netloc


def journal_box(page):
    source = page.locator("[data-value='LY']").or_(page.get_by_text("文献来源", exact=True)).filter(visible=True)
    row = source.locator("xpath=ancestor::*[.//input[not(@type) or @type='text' or @type='search']][1]")
    return row.get_by_role("textbox").filter(visible=True)


def search_button(page):
    return page.get_by_role("button", name=SEARCH_BUTTON).filter(visible=True)


def advanced_form_ready(page):
    return webvpn_page(page) and journal_box(page).count() == 1 and search_button(page).count() == 1


def open_link(page, link, ready, failure):
    popups = []
    on_popup = popups.append
    page.on("popup", on_popup)
    try:
        link.click(timeout=20000)
        deadline = time.monotonic() + 35
        while time.monotonic() < deadline:
            candidates = [tab for tab in (*reversed(popups), page) if not tab.is_closed()]
            for tab in candidates:
                if ready(tab):
                    return tab
            if not candidates:
                break
            candidates[0].wait_for_timeout(250)
    finally:
        page.remove_listener("popup", on_popup)
    raise SessionError(failure)


def open_webvpn_search(ctx, new_tab=False):
    for page in ctx.pages:
        if advanced_form_ready(page):
            print("已识别打开的知网高级检索页。", flush=True)
            return page

    portal = ctx.new_page() if new_tab or not ctx.pages else ctx.pages[0]
    portal.goto(VPN_HOME, wait_until="domcontentloaded", timeout=60000)
    card = portal.get_by_role("link", name=CNKI_CARD).filter(visible=True).last
    if not card.is_visible():
        print("请在脚本打开的 Chrome 中完成青海师大 WebVPN 登录。登录后脚本会自动继续。", flush=True)
        print(f"学校登录入口：{VPN_LOGIN}", flush=True)
    try:
        card.or_(journal_box(portal)).first.wait_for(state="visible", timeout=LOGIN_TIMEOUT)
    except PlaywrightTimeout as exc:
        raise SessionError("等待 WebVPN 登录或门户加载超时。请确认门户显示「CNKI中国知网」后重试。") from exc

    if advanced_form_ready(portal):
        return portal

    print("已找到学校的知网入口，正在打开高级检索。", flush=True)
    cnki = open_link(
        portal, card,
        lambda tab: webvpn_page(tab) and (
            advanced_form_ready(tab) or tab.get_by_role("link", name=ADVANCED_LINK).first.is_visible()
        ),
        "进入学校门户后未找到知网的高级检索入口。",
    )
    if advanced_form_ready(cnki):
        return cnki

    return open_link(
        cnki, cnki.get_by_role("link", name=ADVANCED_LINK).first, advanced_form_ready,
        "已打开高级检索入口，但没有识别到「文献来源」输入框和「检索」按钮。请查看 Chrome 当前页面。",
    )


def result_total(page):
    if not page.locator("#selectCheckAll1").is_visible():
        return None
    try:
        body = page.locator("body").inner_text(timeout=2000)
    except PlaywrightTimeout:
        return None
    match = SEARCH_TOTAL.search(body)
    if match:
        return int(match.group(1).replace(",", "").replace("，", ""))
    return None


def existing_results(ctx, journal):
    condition = re.compile(rf"^[\s（(]*文献来源\s*[:：]\s*{re.escape(journal)}\s*[（(]\s*精确\s*[）)][\s）)]*$")
    for page in reversed(ctx.pages):
        if webvpn_page(page) and page.get_by_text(condition).first.is_visible():
            total = result_total(page)
            if total:
                return page, total
    return None


def search_total(page, journal):
    deadline = time.monotonic() + 45
    waiting_for_verification = False
    while time.monotonic() < deadline:
        if vpn_login_page(page.url):
            raise SessionError("WebVPN 会话已过期，请重新运行脚本并在 Chrome 中登录。")
        total = result_total(page)
        if total is not None:
            return total
        verifying = any(
            frame.get_by_text(SEARCH_VERIFICATION).first.is_visible()
            for frame in page.frames
        )
        if verifying:
            if not waiting_for_verification:
                print("知网要求安全验证，请在 Chrome 中手动完成，脚本会继续等待。", flush=True)
                deadline = time.monotonic() + LOGIN_TIMEOUT / 1000
                waiting_for_verification = True
        else:
            if waiting_for_verification:
                deadline = time.monotonic() + 45
                waiting_for_verification = False
            try:
                body = page.locator("body").inner_text(timeout=2000)
            except PlaywrightTimeout:
                continue
            empty = re.search(r"共找到\s*0\s*条|未找到相关文献|暂无数据", body)
            if empty:
                return 0
        page.wait_for_timeout(500)
    if waiting_for_verification:
        raise SessionError("等待知网安全验证超时，请重新运行并在 Chrome 中完成验证。")
    raise RuntimeError(f"知网未返回「{journal}」的检索结果，请查看 Chrome 中的页面状态。")


def do_search(page, journal):
    """在文献来源中直接填入完整刊名并提交检索。"""
    if vpn_login_page(page.url):
        raise SessionError("WebVPN 会话已过期，请重新运行脚本并在 Chrome 中登录。")
    if not webvpn_page(page):
        raise SessionError("当前高级检索页未经过青海师大 WebVPN。")
    button = search_button(page)
    box = journal_box(page)
    try:
        button.wait_for(state="visible", timeout=15000)
        box.wait_for(state="visible", timeout=15000)
    except PlaywrightTimeout as exc:
        raise RuntimeError("高级检索页未显示可用的「文献来源」输入框和「检索」按钮。") from exc
    print(f"正在检索「{journal}」…", flush=True)
    box.fill(journal, timeout=10000)
    box.blur(timeout=10000)
    button.click(timeout=15000)
    return search_total(page, journal)


def filter_journal_results(page, journal, total):
    """结果混入相关期刊时，按知网左侧的文献来源分组限定刊名。"""
    heading = page.locator("dt, li").get_by_text("文献来源", exact=True).filter(visible=True).first
    if not heading.count():
        return total
    panel = heading.locator("xpath=ancestor::*[self::ul or self::dl][1]")
    option = panel.get_by_role("link", name=journal, exact=True).filter(visible=True).first
    try:
        if not option.is_visible():
            heading.click(timeout=8000)
        option.wait_for(state="visible", timeout=8000)
    except PlaywrightTimeout:
        return total
    label = option.locator("xpath=ancestor::li[1]").inner_text(timeout=5000)
    match = re.search(r"[（(]\s*([0-9,，]+)\s*[）)]\s*$", label)
    if not match:
        return total
    exact_total = int(match.group(1).replace(",", "").replace("，", ""))
    if not 0 < exact_total < total:
        return total

    print(f"已找到「{journal}」来源分组，共 {exact_total:,} 条，正在限定检索范围。", flush=True)
    option.click(timeout=10000)
    deadline = time.monotonic() + 20
    while time.monotonic() < deadline:
        if result_total(page) == exact_total:
            return exact_total
        page.wait_for_timeout(250)
    raise RuntimeError(f"选定「{journal}」来源后，知网结果页未更新到 {exact_total:,} 条。")


def result_boxes(page):
    return page.locator("table.result-table-list tbody input[type='checkbox'], input.cbItem").filter(visible=True)


def page_counter(page):
    return page.get_by_text(PAGE_COUNTER).filter(visible=True).first


def curpage(page):
    counter = page_counter(page)
    if counter.count():
        match = PAGE_COUNTER.fullmatch(counter.inner_text(timeout=3000))
        if match:
            return int(match.group(1))
    return int(page.locator("#curPageHid").input_value(timeout=3000))


def wait_result_page(page, number, total):
    counter = page_counter(page)
    if counter.count():
        expect(counter).to_have_text(re.compile(rf"^\s*{number}\s*/\s*\d+\s*$"), timeout=15000)
    else:
        expect(page.locator("#curPageHid")).to_have_value(str(number), timeout=15000)
    rows = min(PER, total - (number - 1) * PER)
    expect(result_boxes(page)).to_have_count(rows, timeout=15000)


def set_per50(page, total):
    menu = page.locator("#perPageDiv").filter(visible=True)
    if not menu.count():
        menu = page.get_by_text("显示", exact=True).filter(visible=True).locator(
            "xpath=ancestor::*[.//*[normalize-space(text())='20' or normalize-space(text())='50']][1]"
        ).first
    value = re.compile(r"^(?:10|20|30|50)$")
    trigger = menu.locator(".sort-default").or_(menu.get_by_text(value)).filter(visible=True).first
    print("正在切换为每页 50 条…", flush=True)
    try:
        trigger.wait_for(state="visible", timeout=12000)
        if trigger.inner_text().strip() != str(PER):
            trigger.click(timeout=12000)
            choice = menu.locator("li[data-val='50']").or_(menu.get_by_text(str(PER), exact=True))
            choice.filter(visible=True).first.click(timeout=12000)
        expect(trigger).to_have_text(str(PER), timeout=12000)
        wait_result_page(page, curpage(page), total)
    except (PlaywrightError, AssertionError, ValueError) as exc:
        raise RuntimeError("无法确认知网结果页已切换为每页 50 条，请查看「显示」菜单和页面提示。") from exc
    print("已确认每页 50 条。", flush=True)


def clear_sel(page):
    count = page.locator("#selectCount")
    if int(count.inner_text(timeout=10000).strip()) != 0:
        page.get_by_role("link", name="清除", exact=True).filter(visible=True).first.click(timeout=10000)
        expect(count).to_have_text("0", timeout=10000)


def goto_page(page, target, total):
    current = curpage(page)
    while current != target:
        link = page.locator(f".pagesnums a[data-curpage='{target}']").filter(visible=True).first
        if link.is_visible():
            next_page = target
        elif current < target:
            link = page.locator("#Page_next_top, #PageNext").filter(visible=True).first
            next_page = current + 1
        else:
            link = page.locator("#Page_prev_top, #PagePrev").filter(visible=True).first
            next_page = current - 1
        first_row = result_boxes(page).first
        old_value = first_row.get_attribute("value", timeout=3000)
        link.click(timeout=10000)
        wait_result_page(page, next_page, total)
        if old_value is not None:
            expect(first_row).not_to_have_attribute("value", old_value, timeout=10000)
        current = next_page


def select_upto(page, want, total):
    count = page.locator("#selectCount")
    current = curpage(page)
    selected = 0
    remaining = want
    while remaining:
        wait_result_page(page, current, total)
        boxes = result_boxes(page)
        available = boxes.count()
        needed = min(remaining, available)
        select_all = page.locator("#selectCheckAll1")
        if needed == available and not select_all.is_checked():
            select_all.click(timeout=12000)
        else:
            for index in range(needed):
                box = boxes.nth(index)
                if box.is_enabled():
                    box.check(timeout=10000)
        try:
            expect(count).to_have_text(str(selected + needed), timeout=2000)
        except AssertionError:
            for index in range(needed):
                box = boxes.nth(index)
                if box.is_enabled() and not box.is_checked():
                    box.check(timeout=10000)
        actual = int(count.inner_text(timeout=10000).strip())
        if not selected <= actual <= selected + needed:
            raise RuntimeError(f"第 {current} 页勾选计数异常：从 {selected} 变为 {actual}。")
        if actual != selected + needed:
            print(f"      第 {current} 页共处理 {needed} 条，知网新增 {actual - selected} 条，按实际计数继续。", flush=True)
        selected = actual
        print(f"      第 {current} 页，已选 {selected}/{want} 条", flush=True)
        remaining -= needed
        if remaining:
            current += 1
            goto_page(page, current, total)
    return selected


def journal_source(source):
    normalized = CM.norm(source)
    return CM.ALIAS.get(normalized, normalized)


def export_header(row):
    return row[0] in {"SrcDatabase-来源库", "来源库"} and row[1] in {"Title-题名", "题名"}


def batch_complete(path, expected, journal=None):
    if not path.is_file():
        return False
    parsed = CM.parse(str(path))
    return parsed is not None and len(parsed["rows"]) == expected and all(
        len(row) == EXPORT_COLUMNS and (journal is None or (
            not export_header(row) and journal_source(row[4]) == journal_source(journal)
        )) for row in parsed["rows"]
    )


def export_fields(page, *, checked=False):
    legacy = "input[type='checkbox'][name='newdefine_selfFiledList']"
    role = page.get_by_role("checkbox", name=EXPORT_FIELD_LABEL, checked=True if checked else None)
    return role.or_(page.locator(legacy + (":checked" if checked else "")).filter(visible=True))


def cnki_login_visible(page):
    return (
        page.locator("#TextBoxPwd").is_visible()
        or page.get_by_text("账号登录", exact=True).filter(visible=True).first.is_visible()
        or bool(re.search(r"(?:中国知网|CNKI)\s*[-－—]\s*登录", page.title(), re.I))
    )


def export_xls(page, path, expected):
    """导出与分析 -> 导出文献 -> 自定义 -> 全选字段 -> xls 下载到 path"""
    page.get_by_role("link", name="导出与分析", exact=True).filter(visible=True).first.hover(timeout=10000)
    page.get_by_role("link", name="导出文献", exact=True).filter(visible=True).first.hover(timeout=10000)
    print("      正在打开知网自定义导出页…", flush=True)
    with page.expect_popup(timeout=30000) as popup:
        page.get_by_role("link", name="自定义", exact=True).filter(visible=True).first.click(timeout=10000)
    ep = popup.value
    try:
        select_all = ep.get_by_role("link", name="全选", exact=True).or_(
            ep.get_by_role("button", name="全选", exact=True)
        ).filter(visible=True).first
        xls = ep.locator("#litoexcel a, a#litoexcel, button#litoexcel").or_(
            ep.get_by_role("link", name="xls", exact=True)
        ).filter(visible=True).first
        deadline = time.monotonic() + 30
        waiting_for_login = False
        while time.monotonic() < deadline:
            if select_all.is_visible() and xls.is_visible():
                break
            if vpn_login_page(ep.url):
                raise SessionError("WebVPN 会话已过期，请重新运行脚本并在 Chrome 中登录。")
            if not waiting_for_login and cnki_login_visible(ep):
                ep.bring_to_front()
                print("知网要求导出登录。请在当前标签页完成登录并保持窗口打开，脚本会接着下载这批。", flush=True)
                deadline = time.monotonic() + LOGIN_TIMEOUT / 1000
                waiting_for_login = True
            ep.wait_for_timeout(500)
        else:
            if waiting_for_login:
                raise SessionError("等待知网导出登录超时，已下载的分件可在下次运行时继续使用。")
            raise RuntimeError("自定义导出页未显示「全选」和「xls」按钮。")
        if waiting_for_login:
            print("知网登录已完成，继续导出当前批次。", flush=True)

        checked = export_fields(ep, checked=True)
        if checked.count() < EXPORT_COLUMNS:
            select_all.click(timeout=10000)
        try:
            expect(checked).to_have_count(EXPORT_COLUMNS, timeout=10000)
        except AssertionError as exc:
            raise RuntimeError(f"已找到 {export_fields(ep).count()} 个导出字段，已勾选 {checked.count()} 个，预期为 {EXPORT_COLUMNS} 个。") from exc

        print(f"      已全选 {EXPORT_COLUMNS} 个字段，正在下载 {expected} 条 XLS…", flush=True)
        with TemporaryDirectory(dir=path.parent) as tmp:
            pending = Path(tmp) / path.name
            with ep.expect_download(timeout=150000) as dl:
                xls.click(timeout=10000)
            dl.value.save_as(str(pending))
            if not batch_complete(pending, expected):
                raise RuntimeError(f"XLS 的条数或字段不完整，预期为 {expected} 条、{EXPORT_COLUMNS} 列。")
            pending.replace(path)
    finally:
        if not ep.is_closed():
            ep.close()


def export_window(page, journal, start, want, total):
    out = OUT / ("CNKI-gap-%s-p%d.xls" % (safe(journal), start))
    if batch_complete(out, want, journal):
        print(f"  第 {start} 页起的 {want} 条已保存，继续下一批。", flush=True)
        return out
    print(f"  第 {start} 页起，准备导出 {want} 条…", flush=True)
    prepared = False
    for attempt in range(1, 4):
        try:
            if not prepared or page.locator("#selectCount").inner_text(timeout=10000).strip() != str(selected):
                prepared = False
                clear_sel(page)
                goto_page(page, start, total)
                selected = select_upto(page, want, total)
                prepared = True
            if selected == 0:
                raise RuntimeError("知网未确认这批的任何勾选记录。")
            export_xls(page, out, selected)
            print(f"  已保存 {out.name}（知网勾选 {selected} 条）", flush=True)
            return out
        except SessionError:
            raise
        except (PlaywrightError, AssertionError, RuntimeError, ValueError) as exc:
            message = str(exc).partition("\n")[0] or type(exc).__name__
            if page.is_closed():
                raise RuntimeError("知网结果页已关闭，导出已停止。已保存的分件可在下次运行时继续使用。") from exc
            if attempt == 3:
                raise RuntimeError(f"第 {start} 页起的分件导出失败。已完成的分件可在下次运行时继续使用。{message}") from exc
            print(f"      第 {attempt} 次导出未完成，准备重试。{message}", flush=True)


# ---------------------------------------------------------------- 合并 / 排序
def merge_out(files, journal):
    """把本刊的分件合并到总表，成功后删除分件。"""
    groups = {}
    skipped = 0
    canonical = journal_source(journal)
    for f in files:
        d = CM.parse(str(f))
        if not d:
            raise RuntimeError(f"分件无法读取：{f.name}")
        rows = [row for row in d["rows"] if not export_header(row) and journal_source(row[4]) == canonical]
        skipped += len(d["rows"]) - len(rows)
        groups.setdefault(canonical, []).append({"file": f, "rows": rows, "prefix": d["prefix"], "suffix": d["suffix"]})
    if skipped:
        print(f"合并时排除了 {skipped} 行非本刊数据或重复表头。", flush=True)
    if not any(item["rows"] for item in groups.get(canonical, [])):
        raise RuntimeError(f"下载分件中没有找到「{journal}」的有效题录。")
    res = []
    for canon in sorted(groups):
        items = groups[canon]
        master = DST / ("CNKI_%s.xls" % canon)
        seen = set(); outrows = []
        if master.exists():
            m = CM.parse(str(master))
            if not m:
                raise RuntimeError(f"无法读取现有总表：{master}。已保留下载分件。")
            for r in m["rows"]:
                k = CM.keyof(r)
                if k not in seen:
                    seen.add(k); outrows.append(r)
        raw = 0
        for it in items:
            raw += len(it["rows"])
            for r in it["rows"]:
                k = CM.keyof(r)
                if k not in seen:
                    seen.add(k); outrows.append(r)
        outrows.sort(key=lambda row: row[7], reverse=True)
        body = items[0]["prefix"] + chr(10)
        body += chr(10).join("<tr><td>" + "</td><td>".join(CM.esc(c) for c in r) + "</td></tr>" for r in outrows)
        body += chr(10) + items[0]["suffix"]
        with TemporaryDirectory(dir=master.parent) as tmp:
            pending = Path(tmp) / master.name
            pending.write_text(body, encoding="utf-8")
            pending.replace(master)
        for it in items:
            try: it["file"].unlink()
            except Exception: pass
        res.append((canon, len(items), raw, len(outrows)))
    return res


def export_results(page, journal, total):
    if total:
        total = filter_journal_results(page, journal, total)
    target = min(total, CAP)
    print(f"知网共 {total:,} 条，本次导出前 {target:,} 条。", flush=True)
    if target == 0:
        return

    set_per50(page, total)
    files = []
    for offset in range(0, target, BATCH):
        start_page = offset // PER + 1
        want = min(BATCH, target - offset)
        files.append(export_window(page, journal, start_page, want, total))

    for canon, files_count, raw, merged_count in merge_out(files, journal):
        master = DST / f"CNKI_{canon}.xls"
        print(f"已核对 {files_count} 个分件，共 {raw:,} 条。合并去重后总表有 {merged_count:,} 条。", flush=True)
        print(f"总表：{master}", flush=True)


# ---------------------------------------------------------------- 主流程
def main():
    parser = argparse.ArgumentParser(description="通过青海师大 WebVPN 导出知网期刊题录")
    parser.add_argument("journal", nargs="?", default=JOURNAL, help="知网文献来源中的刊名")
    parser.add_argument("--existing-chrome", action="store_true", help="连接当前已开启本机调试的 Chrome")
    parser.add_argument("--locate-only", action="store_true", help="只检索期刊，停在结果页")
    args = parser.parse_args()
    j = args.journal.strip()
    if not j:
        j = input("请输入文献来源（刊名）：").strip()
    if not j:
        return
    print("== 刊名：%s ==" % j)
    proxy_server = os.environ.get("CNKI_PROXY", "").strip()
    proxy = {"server": proxy_server} if proxy_server else None
    with sync_playwright() as p, ExitStack() as stack:
        if args.existing_chrome:
            print("正在连接当前 Chrome。如有调试连接请求，请在 Chrome 中确认。", flush=True)
            try:
                browser = p.chromium.connect_over_cdp("remote-debugging://chrome", timeout=90000)
            except PlaywrightError as exc:
                raise SessionError("连接当前 Chrome 失败。请在 Chrome 打开 chrome://inspect/#remote-debugging，启用调试连接后重试。") from exc
            stack.callback(browser.close)
            ctx = browser.contexts[0]
        else:
            ctx = stack.enter_context(p.chromium.launch_persistent_context(
                UD, channel="chrome", headless=False, locale="zh-CN", accept_downloads=True,
                viewport={"width": 1400, "height": 900}, proxy=proxy,
            ))
        current = existing_results(ctx, j)
        if current:
            page, total = current
            print(f"已识别打开的「{j}」检索结果页。", flush=True)
        else:
            page = open_webvpn_search(ctx, new_tab=args.existing_chrome)
            total = do_search(page, j)
        if args.locate_only:
            print(f"「{j}」共找到 {total:,} 条结果。", flush=True)
            page.bring_to_front()
            if not args.existing_chrome:
                print("已停在检索结果页。关闭此标签页即可结束。", flush=True)
                page.wait_for_event("close", timeout=0)
            return
        if total:
            DST.mkdir(parents=True, exist_ok=True)
        export_results(page, j, total)


if __name__ == "__main__":
    try:
        main()
    except (PlaywrightError, RuntimeError, OSError) as exc:
        print(f"运行失败：{exc}", file=sys.stderr, flush=True)
        raise SystemExit(1) from None
