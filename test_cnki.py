"""仅在临时目录、独立的无头浏览器中测试。所有页面都由本地路由提供。"""
import csv
import json
import os
import time
from contextlib import nullcontext
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import Mock, patch

from playwright.sync_api import sync_playwright

import cnki_all as a
import cnki_merge as cm


def record(i):
    row = [""] * 18
    row[1], row[4], row[7] = f"题名{i}", "测试刊", f"2025-{i%12+1:02}-01"
    return row


def write_part(path, ids):
    cm.write_master(path, {"prefix": "<tr><th>题名</th></tr>", "suffix": ""}, [record(i) for i in ids])


class DataTest(unittest.TestCase):
    def test_markup_does_not_mask_a_different_title(self):
        self.assertEqual(a.title_key("A<i>B</i>\u00adC"), "ABC")
        self.assertNotEqual(a.title_key("A<i>B</i>C"), "AC")
    def test_title_markup_preserves_superscript_content(self):
        self.assertEqual(a.title_key("聚居区<sup>①</sup>中小学"), a.title_key("聚居区①中小学"))
        self.assertNotEqual(a.title_key("聚居区<sup>①</sup>中小学"), a.title_key("聚居区中小学"))
        self.assertNotEqual(a.title_key("CO<sub>2</sub>"), a.title_key("CO"))

    def test_missing_source_excluded(self):
        with TemporaryDirectory(dir=Path.cwd()) as folder:
            root = Path(folder)
            logs = []
            with patch.multiple(a, OUT=root, DST=root, DONE_FILE=root/"done", LOG=logs.append), \
                    patch.object(a, "browser", return_value=nullcontext(Mock())), \
                    patch.object(a, "export_journal", side_effect=[a.MissingSource(), None]):
                self.assertEqual(a.run_queue(["甲", "乙"]), (["乙"], []))
            self.assertIn("未找到 1 本，未运行 0 本。本次导出成功率 100.0%", "".join(logs))
            self.assertIn("甲,未找到", (root/"CNKI_运行统计.csv").read_text(encoding="utf-8-sig"))

    def test_missing_mark_survives_success_and_skips_next_run(self):
        with TemporaryDirectory(dir=Path.cwd()) as folder:
            root = Path(folder)
            done = root/"done"
            done.write_text("已完成\n", encoding="utf8")
            with patch.multiple(a, OUT=root, DST=root, DONE_FILE=done), patch.object(
                    a, "browser", return_value=nullcontext(Mock())), patch.object(
                    a, "export_journal", side_effect=a.MissingSource()) as export:
                a.run_queue(["未收录"])
                a._save_done("新刊")
                self.assertEqual(a._load_done(), {"已完成","未收录","新刊"})
                self.assertIn("未收录【未找到】", done.read_text("utf8"))
                self.assertEqual(set(a.read_journal_list(done)),a._load_done())
                a.run_queue(["未收录"])
                export.assert_called_once()
                a._save_done("未收录")
                self.assertNotIn("【未找到】", done.read_text("utf8"))

    def test_existing_checkpoint_missing_not_marked(self):
        with TemporaryDirectory(dir=Path.cwd()) as folder:
            root = Path(folder)
            (root/"CNKI-gap-甲.json").write_text("{}")
            with patch.multiple(a, OUT=root, DST=root, DONE_FILE=root/"done"), patch.object(
                    a, "browser", return_value=nullcontext(Mock())), patch.object(
                    a, "export_journal", side_effect=a.MissingSource()):
                self.assertEqual(a.run_queue(["甲"]), ([],["甲"]))
                self.assertFalse(a.DONE_FILE.exists())

    def test_zero_results_marked(self):
        with TemporaryDirectory(dir=Path.cwd()) as folder:
            root = Path(folder)
            session = Mock(adv="local")
            session.search.return_value = 0
            with patch.multiple(a, OUT=root, DST=root, DONE_FILE=root/"done"), patch.object(
                    a, "browser", return_value=nullcontext(session)):
                a.run_queue(["甲"])
                self.assertEqual(a.DONE_FILE.read_text("utf8").strip(), "甲【未找到】")

    def test_stats_and_queue(self):
        with TemporaryDirectory(dir=Path.cwd()) as folder:
            root = Path(folder)
            done = root/"done.txt"
            done.write_text("已完成\n", encoding="utf-8")
            logs = []
            def export(session, name):
                session.stats.target = 1000
                session.stats.verified = 1000 if name == "甲" else 500
                if name == "乙":
                    session.stats.verifications = 2
                    raise a.PauseQueue("验证超时")
                if name == "丙":
                    raise a.Stopped()
            with patch.multiple(a, OUT=root, DST=root, DONE_FILE=done, LOG=logs.append), \
                    patch.object(a, "browser", side_effect=lambda: nullcontext(Mock())), \
                    patch.object(a, "export_journal", side_effect=export):
                ok, fail = a.run_queue(["已完成", "甲", "乙", "丙"])
                self.assertEqual((ok, fail), (["已完成", "甲"], ["乙"]))
                self.assertIn("成功率 50.0%", "".join(logs))
                with self.assertRaises(a.Stopped):
                    a.run_queue(["丙"])
            with (root/"CNKI_运行统计.csv").open(encoding="utf-8-sig", newline="") as f:
                rows = list(csv.DictReader(f))
            self.assertEqual([r["状态"] for r in rows], ["完成", "暂停", "已停止"])
            self.assertEqual([r["验证次数"] for r in rows], ["0","2","0"])
            self.assertEqual(rows[1]["核验进度"], "50.0%")

    def test_restore_minimized_browser(self):
        page = Mock()
        page.is_closed.return_value = False
        client = page.context.new_cdp_session.return_value
        client.send.return_value = {"windowId": 17, "bounds": {"windowState": "minimized"}}
        a.show_browser(page)
        client.send.assert_called_with("Browser.setWindowBounds", {
            "windowId": 17, "bounds": {"windowState": "normal"}})
        client.detach.assert_called_once()
        page.bring_to_front.assert_called_once()

    def test_full_batches_keep_duplicates_and_changed_titles(self):
        with TemporaryDirectory(dir=Path.cwd()) as folder:
            root = Path(folder)
            session = Mock(adv="local", stats=a.JournalStats())
            session.search.return_value = 503
            session.prepare.return_value = ["旧目录"]
            session.select.side_effect = lambda start, target, want: ["旧题名"] * want
            session.download.side_effect = lambda path: write_part(path, [1] * (500 if "p1." in path.name else 3))
            with patch.multiple(a, OUT=root, DST=root, DONE_FILE=root/"done"):
                a.export_journal(session, "测试刊")
            rows = cm.parse(root/"CNKI_测试刊.xls")["rows"]
            self.assertEqual([r[1] for r in rows], ["题名1"] * 503)
            self.assertEqual(session.download.call_count, 2)
            self.assertEqual(session.stats.verified, 503)

    def test_missing_or_malformed_rows(self):
        for rows in ([], [record(1)], [record(1), record(2)[:-1]]):
            with self.subTest(rows=rows), self.assertRaises(a.BatchError):
                a.validate({"rows": rows}, "测试刊", 2, set(), ["题名1", "题名2"])

    def test_download_diagnostics_and_partial_output(self):
        with TemporaryDirectory(dir=Path.cwd()) as folder:
            path = Path(folder)/"bad.xls"
            write_part(path, range(499))
            with self.assertRaisesRegex(a.IncompleteExport, r"应有 500 条，实际 499.*表格数据行 499"):
                a.read_download(path, "测试刊", 500, set(), [f"题名{i}" for i in range(500)])
            self.assertEqual(len(cm.parse(path)["rows"]), 499)
            path.write_text("<html><body>invalid response</body></html>", encoding="utf-8")
            with self.assertRaisesRegex(a.IncompleteExport, "不可解析.*未找到题录表格"):
                a.read_download(path, "测试刊", 500, set(), [f"题名{i}" for i in range(500)])
            write_part(path, range(2))
            path.write_text(path.read_text(encoding="utf-8"), encoding="utf-16")
            self.assertEqual(len(a.read_download(path, "测试刊", 2, set(), ["题名0", "题名1"])[0]["rows"]), 2)

    def test_repeated_incomplete_exports_continue_queue(self):
        with TemporaryDirectory(dir=Path.cwd()) as folder:
            root = Path(folder)
            logs = []
            def export(session, name):
                raise a.IncompleteExport("分件行数不符，应有 500 条，实际 499")
            with patch.multiple(a, OUT=root, DST=root, DONE_FILE=root/"done", LOG=logs.append), \
                    patch.object(a, "browser", return_value=nullcontext(Mock())), \
                    patch.object(a, "export_journal", side_effect=export) as run:
                self.assertEqual(a.run_queue(["甲", "乙", "丙"]), ([], ["甲", "乙", "丙"]))
            self.assertEqual(run.call_count, 6)
            self.assertNotIn("暂停队列", "".join(logs))
            with (root/"CNKI_运行统计.csv").open(encoding="utf-8-sig", newline="") as f:
                self.assertEqual([r["状态"] for r in csv.DictReader(f)], ["失败"] * 6)

    def test_incomplete_retry_keeps_original_part_and_checkpoint(self):
        with TemporaryDirectory(dir=Path.cwd()) as folder:
            root = Path(folder)
            old = root/"CNKI-gap-测试刊-p1.xls"
            write_part(old, range(3))
            previous = old.read_bytes()
            session = Mock()
            session.adv = "local"
            session.stats = a.JournalStats()
            session.search.return_value = 500
            session.prepare.return_value = ["题名0"]
            session.select.side_effect = lambda start, target, want: [f"题名{i}" for i in range(want)]
            batches = iter([range(501), range(501)])
            session.download.side_effect = lambda path: write_part(path, next(batches))
            with patch.multiple(a, OUT=root, DST=root, DONE_FILE=root/"done"):
                with self.assertRaisesRegex(a.IncompleteExport, "实际 501"):
                    a.export_journal(session, "测试刊")
                self.assertFalse(a.DONE_FILE.exists())
                self.assertFalse((root/"CNKI_测试刊.xls").exists())
                self.assertEqual(old.read_bytes(), previous)
                self.assertEqual(session.download.call_count, 2)

    def test_repeated_positions_resume_without_padding(self):
        with TemporaryDirectory(dir=Path.cwd()) as folder:
            root = Path(folder)
            session = Mock(adv="local", stats=a.JournalStats())
            session.search.return_value = 501
            titles = [f"题名{i}" for i in range(486)] + [f"题名{i}" for i in range(14)]
            session.prepare.return_value = titles[:50]
            session.row_ids = [[f"TEST2026{i:04}", "作者", "测试刊", "2026"] for i in [*range(486), *range(14)]]
            session.select.side_effect = [titles, a.Stopped(), ["题名486"]]
            batches = iter([range(486), [486]])
            session.download.side_effect = lambda path: write_part(path, next(batches))
            with patch.multiple(a, OUT=root, DST=root, DONE_FILE=root/"done"):
                with self.assertRaises(a.Stopped):
                    a.export_journal(session, "测试刊")
                self.assertFalse(a.DONE_FILE.exists())
                self.assertEqual(session.download.call_count, 1)
                session.stats = a.JournalStats()
                a.export_journal(session, "测试刊")
                self.assertEqual(session.stats.shortfall, 14)
                self.assertEqual(session.stats.verified, 487)
                self.assertEqual(session.stats.target, 501)
                session.stats.record("完成")
                with (root/"CNKI_运行统计.csv").open(encoding="utf-8-sig") as f:
                    stat = next(csv.DictReader(f))
                self.assertEqual((stat["已核验条数"], stat["目标条数"], stat["核验进度"]),
                                 ("487", "501", "97.2%"))
                self.assertIn("已保存批次缺14条", stat["状态"])
                self.assertEqual(session.download.call_count, 2)
                self.assertEqual(len(cm.parse(root/"CNKI_测试刊.xls")["rows"]), 487)

    def check_batch(self, target, counts, expected):
        with TemporaryDirectory(dir=Path.cwd()) as folder:
            root = Path(folder)
            session = Mock(adv="local", stats=a.JournalStats())
            session.search.return_value = target
            session.prepare.return_value = ["题名"]
            session.select.return_value = ["题名"] * target
            batches = iter(counts)
            session.download.side_effect = lambda path: write_part(path, range(next(batches)))
            with patch.multiple(a, OUT=root, DST=root, DONE_FILE=root/"done"):
                a.export_journal(session, "测试刊")
                self.assertIn("测试刊", a._load_done())
            self.assertEqual(session.download.call_count, len(counts))
            self.assertEqual(len(cm.parse(root/"CNKI_测试刊.xls")["rows"]), expected)
            self.assertEqual(session.stats.shortfall, target-expected)
            if target > expected:
                self.assertIn(f"缺 {target-expected} 条", (root/"CNKI_异常记录.log").read_text("utf8"))

    def test_short_492_saved_immediately(self):
        self.check_batch(500, [492], 492)

    def test_450_is_accepted(self):
        self.check_batch(500, [450], 450)

    def test_defer_all_valid_short_files(self):
        for n in (449, 420, 399):
            self.check_batch(500, [n], n)
        self.check_batch(100, [80], 80)

    def test_second_pass_order_and_restart(self):
        with TemporaryDirectory(dir=Path.cwd()) as folder:
            root = Path(folder)
            session = Mock(adv="local")
            session.search.return_value = 5
            titles = [f"题名{i}" for i in range(5)]
            session.prepare.return_value = titles
            session.select.return_value = titles
            session.ready.return_value = {"titles":titles}
            batches = iter([[0,1,4], range(5), [2], [3]])
            session.download.side_effect = lambda path: write_part(path, next(batches))
            with patch.multiple(a, OUT=root, DST=root, DONE_FILE=root/"done"), patch.object(
                    a, "browser", side_effect=lambda: nullcontext(session)):
                self.assertEqual(a.run_queue(["甲","乙"]), (["乙"], ["甲"]))
                self.assertEqual([c.args[0] for c in session.search.call_args_list], ["甲","乙","甲"])
                self.assertTrue(a.pending_file("甲").exists())
                self.assertEqual(session.pick_missing.call_args.args[-2], [2,3])
                self.assertEqual(a.run_queue(["甲","乙"]), (["甲","乙"], []))
                self.assertEqual(session.pick_missing.call_args.args[-2], [3])
                self.assertFalse(a.pending_file("甲").exists())
                rows = cm.parse(root/"CNKI_甲.xls")["rows"]
                self.assertCountEqual([r[1] for r in rows], titles)
                self.assertEqual(session.download.call_count, 4)

    def test_last_page_only_after_resume(self):
        with TemporaryDirectory(dir=Path.cwd()) as folder:
            root = Path(folder)
            session = Mock(adv="local", stats=a.JournalStats())
            session.search.return_value = 6000
            titles = [f"题名{i}" for i in range(6000)]
            session.prepare.return_value = titles[:50]
            def select(start, target, want):
                session.offset = (start-1)*50
                return titles[session.offset:session.offset+want]
            session.select.side_effect = select
            session.download.side_effect = lambda path: write_part(path, range(session.offset,min(5999,session.offset+500)))
            with patch.multiple(a, OUT=root, DST=root, DONE_FILE=root/"done"):
                a.export_journal(session,"甲")
                self.assertEqual(a.repair_plan("甲",6000,1), {"111":{"gap":1,"items":[[120,50,"题名5999"]]}})
                session.clear.return_value = 1
                session.ready.return_value = {"titles": titles[-50:][::-1]}
                session.download.side_effect = lambda path: write_part(path,[5999])
                a.supplement(session,"甲",6000,root/"CNKI_甲.xls")
                session.goto.assert_called_once_with(1,120,6000,0)
                self.assertEqual(session.pick_missing.call_args.args[3], [0])
                self.assertEqual(session.stats.verified,6000)
                self.assertFalse(a.pending_file("甲").exists())

    def test_legacy_batch_from_log(self):
        with TemporaryDirectory(dir=Path.cwd()) as folder:
            root = Path(folder)
            line = "《甲》 [缺行保存] 第 111 页起已保存 481/500 条，缺 19 条。"
            (root/"CNKI_异常记录.log").write_text(line+"\n"+line,encoding="utf8")
            with patch.object(a,"OUT",root):
                self.assertEqual(a.repair_plan("甲",6000,19),{"111":{"gap":19,"items":[]}})
                self.assertEqual(a.repair_plan("甲",6000,18),{})

    def test_legacy_gaps_and_limit(self):
        with TemporaryDirectory(dir=Path.cwd()) as folder:
            root = Path(folder)
            (root/"done").write_text("甲", encoding="utf8")
            write_part(root/"CNKI_甲.xls", [1,2])
            session = Mock(adv="local")
            session.search.side_effect = a.PauseQueue("HTTP 429")
            with patch.multiple(a, OUT=root, DST=root, DONE_FILE=root/"done"), patch.object(
                    a, "browser", return_value=nullcontext(session)):
                a.JournalStats("甲",target=3,verified=2,shortfall=1).record("完成")
                self.assertEqual(a.run_queue(["甲"]), ([],["甲"]))
                self.assertTrue(a.pending_file("甲").exists())
                session.download.assert_not_called()
                self.assertEqual(len(cm.parse(root/"CNKI_甲.xls")["rows"]), 2)

    def test_locked_file_continues_then_retries(self):
        with TemporaryDirectory(dir=Path.cwd()) as folder:
            root = Path(folder)
            with patch.multiple(a, OUT=root, DST=root, DONE_FILE=root/"done"), patch.object(
                    a, "browser", return_value=nullcontext(Mock())), patch.object(
                    a, "export_journal", side_effect=[PermissionError(), None, None]) as export:
                self.assertEqual(a.run_queue(["甲","乙"]), (["甲","乙"], []))
                self.assertEqual([c.args[1] for c in export.call_args_list], ["甲","乙","甲"])

    def test_changed_search_reuses_old_part_without_selection(self):
        with TemporaryDirectory(dir=Path.cwd()) as folder:
            root = Path(folder)
            path = root/"CNKI-gap-测试刊-p1.xls"
            write_part(path, range(500))
            checkpoint = root/"CNKI-gap-测试刊.json"
            checkpoint.write_text(json.dumps({"search": ["测试刊", 501, "old"],
                "parts": {path.name: a.digest(path)}}), encoding="utf-8")
            session = Mock()
            session.adv = "local"
            session.stats = a.JournalStats()
            session.search.return_value = 500
            session.prepare.return_value = ["题名0"]
            session.select.side_effect = [a.BatchError("页面尚未就绪"),
                [f"题名{i}" for i in range(500)]]
            logs = []
            with patch.multiple(a, OUT=root, DST=root, DONE_FILE=root/"done", LOG=logs.append):
                a.export_journal(session, "测试刊")
                self.assertEqual(len(cm.parse(root/"CNKI_测试刊.xls")["rows"]), 500)
            session.download.assert_not_called()
            session.select.assert_not_called()
            self.assertIn("保留旧分件", "".join(logs))

    def test_windows_and_resume(self):
        with TemporaryDirectory(dir=Path.cwd()) as folder:
            root = Path(folder)
            with patch.multiple(a, OUT=root, DST=root, DONE_FILE=root/"done.txt"):
                class Fake:
                    adv = "local"
                    stats = a.JournalStats()
                    calls = []

                    def search(self, *args):
                        return 6513

                    def prepare(self, target):
                        return ["题名0"]

                    def select(self, start, target, want):
                        self.calls.append(start)
                        if start == 11 and len(self.calls) == 2:
                            raise a.Stopped()
                        self.ids = range((start-1)*50, (start-1)*50+want)
                        return [f"题名{i}" for i in self.ids]

                    def download(self, path):
                        write_part(path, self.ids)

                session = Fake()
                other = root/"CNKI-gap-其它-p1.xls"
                other.write_text("keep")
                with self.assertRaises(a.Stopped):
                    a.export_journal(session, "测试刊")
                self.assertFalse(a.DONE_FILE.exists())
                a.export_journal(session, "测试刊")
                self.assertEqual(session.calls, [1,11] + list(range(11,121,10)))
                self.assertEqual(other.read_text(), "keep")
                rows = cm.parse(root/"CNKI_测试刊.xls")["rows"]
                self.assertEqual(len(rows), 6000)
                self.assertEqual(rows, sorted(rows, key=lambda r:r[7], reverse=True))
                self.assertIn("测试刊", a._load_done())


# 先改变隐藏页码，延迟替换实际行。清除时模拟回首页。
LIST = r"""
<div id="perPageDiv"><div class="sort-default">50</div></div>
<input id="curPageHid" value="1"><span id="selectCount">0</span>
<a href="javascript:filenameClear()">清除</a>
<input type="checkbox" id="selectCheckAll1" onclick="selectAll()">
<table class="result-table-list"><tbody></tbody></table>
<button id="PageNext" onclick="turn(+curPageHid.value+1)">下一页</button>
<a exporttype="selfDefine" onclick="window.open('/export')">自定义</a>
<script>
let selected=[], clicks=[];
function filenameClear(){selected=[];selectCount.innerText=0;turn(1)}
function turn(p){
    curPageHid.value=p;
    setTimeout(()=>render(p), 80);
}
function render(p) {
    selectCheckAll1.checked=false;
    let html='';
    for(let i=(p-1)*50+1;i<=Math.min(501,p*50);i++)
        html+='<tr><td><input type="checkbox" class="cbItem" onclick="selectOne(this)">'+i+'</td><td class="name"><a>题名'+i+'</a></td></tr>';
    document.querySelector('tbody').innerHTML=html;
}
function selectAll(){
    for(const box of document.querySelectorAll('.cbItem')){
        box.checked=true;
        let n=+box.parentElement.innerText;
        selected.push(n);clicks.push(n);
    }
    selectCount.innerText=selected.length;
}
function selectOne(box){
    let n=+box.parentElement.innerText;
    if(box.checked){selected.push(n);clicks.push(n)}
    else selected=selected.filter(v=>v!==n);
    selectCount.innerText=selected.length;
}
render(1)
</script>
"""
EXPORT = """
<div id="fields"></div>
<button id="litoexcel" onclick="downloadXls()">xls</button>
<script>
fields.innerHTML='<input type="checkbox" name="newdefine_selfFiledList">'.repeat(13);
function downloadXls(){
    let link=document.createElement('a');
    link.href=URL.createObjectURL(new Blob(['ok']));
    link.download="test.xls";link.click();
}
</script>
"""


class BrowserTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        chrome = Path("C:/Program Files/Google/Chrome/Application/chrome.exe")
        exe = os.getenv("CNKI_TEST_BROWSER") or (str(chrome) if chrome.exists() else a._find_edge())
        if not exe:
            raise unittest.SkipTest("未安装浏览器")
        with patch.dict(os.environ, TMP=str(Path.cwd()), TEMP=str(Path.cwd())):
            cls.pw = sync_playwright().start()
        cls.addClassCleanup(cls.pw.stop)
        cls.browser = cls.pw.chromium.launch(executable_path=exe, headless=True)
        cls.addClassCleanup(cls.browser.close)

    def setUp(self):
        alert = patch.object(a, "sound_alert")
        self.beep = alert.start()
        self.addCleanup(alert.stop)
        ctx = self.browser.new_context()
        self.addCleanup(ctx.close)
        ctx.route("**/*", lambda route: route.fulfill(content_type="text/html; charset=utf-8",
                  body=EXPORT if route.request.url.endswith("/export") else LIST))
        self.s = a.Session(ctx)
        self.pg = self.s.page
        self.pg.goto("https://offline.test/list?captchaId=test")

    @patch.object(a, "PAGE_INTERVAL", 0)
    def test_slow_rows_reset_and_download(self):
        self.s.prepare(501)
        self.assertEqual(self.s.select(1,501,500), [f"题名{i}" for i in range(1,501)])
        with TemporaryDirectory(dir=Path.cwd()) as folder:
            path = Path(folder)/"test.xls"
            self.s.download(path)
            self.assertEqual(path.read_bytes(), b"ok")
        self.assertEqual(len(self.s.ctx.pages), 1)
        self.assertEqual(self.s.select(11,501,1), ["题名501"])
        self.assertEqual(self.pg.evaluate("clicks"), list(range(1,502)))

    def test_verification(self):
        self.assertFalse(a.page_status(self.pg))
        self.pg.evaluate("""() => {
            let f=document.createElement("iframe");
            f.style.cssText="position:fixed;top:20px;left:20px";
            document.body.appendChild(f);
            f.contentDocument.body.innerText="请依次点击";
            setTimeout(()=>f.remove(),800);
        }""")
        self.assertGreater(self.s.guard(), 0)
        self.beep.assert_called_once()
        self.assertGreater(self.s.stats.wait_seconds, 0)
        self.assertAlmostEqual(self.s.page_interval(), a.PAGE_INTERVAL * 2)
        self.s.recent_checks.extend([a.time.monotonic()] * 4)
        self.assertAlmostEqual(self.s.page_interval(), a.PAGE_INTERVAL * 4)
        with patch.object(a.time, "monotonic", return_value=a.time.monotonic()+601):
            self.assertAlmostEqual(self.s.page_interval(), a.PAGE_INTERVAL)
        self.assertFalse(a.VERIFYING)
        self.pg.set_content('<div style="display:none">请完成安全验证</div>')
        self.assertFalse(a.page_status(self.pg))
        self.pg.set_content("<div>请完成安全验证</div>")
        with patch.object(a, "VERIFY_TIMEOUT", 0), self.assertRaises(a.PauseQueue):
            self.s.guard()
        self.assertFalse(a.VERIFYING)
        with patch.object(a, "STOP", True), self.assertRaises(a.Stopped):
            self.s.guard()

    def test_native_alert_then_slider(self):
        self.pg.evaluate("""() => {
            alert('请完成验证');
            setTimeout(() => {
                const div = document.createElement('div');
                div.style.cssText="position:fixed;top:20px;left:20px";
                div.innerText='拖动下方拼图完成验证';
                document.body.appendChild(div);
                setTimeout(()=>div.remove(),900);
            },120)
        }""")
        self.assertGreater(self.s.guard(),0)
        self.assertEqual(self.s.stats.verifications,1)

    def test_after_slider_with_residual_widgets(self):
        self.pg.set_content("""
          <input class="btn-search">
          <div id="tCaptchaDyMainWrap" style="width:320px;height:90px"></div>
          <div style="position:absolute;left:-9999px">请完成安全验证</div>
          <div style="opacity:0"><iframe srcdoc="请依次点击"></iframe></div>
          <div class="nc-container" style="height:100px">验证成功<canvas></canvas></div>
          <div class="captcha"><canvas id="slider"></canvas></div>
        """)
        self.assertEqual(a.page_status(self.pg), "verify")
        self.pg.evaluate("document.querySelector('#slider').remove()")
        self.assertEqual(a.page_status(self.pg), "")
        self.assertEqual(self.s.guard(), 0)
        self.beep.assert_not_called()

    def test_late_new_tab_takes_over_from_old_tab(self):
        self.pg.set_content("""<button onclick="document.querySelector('div').hidden=false;
              setTimeout(()=>window.open('/list'), 350)">进入</button>
              <div hidden>请完成安全验证</div>""")
        with patch.object(a, "VERIFY_TIMEOUT", 5):
            self.s.follow(self.pg.locator("button"), "#selectCheckAll1")
        self.assertIn(self.pg, self.s.ignored)
        self.assertIsNot(self.pg, self.s.page)
        self.assertFalse(a.VERIFYING)

    def test_login_is_not_verification(self):
        self.pg.set_content("<input id='TextBoxPwd'><script>setTimeout(()=>document.querySelector('input').remove(),700)</script>")
        self.assertGreater(self.s.guard(), 0)
        self.assertEqual(self.s.stats.verifications, 0)
        self.assertEqual(self.s.page_interval(), a.PAGE_INTERVAL)
        self.beep.assert_called_once()

    def test_portal_and_search(self):
        self.pg.context.route("**/home", lambda r: r.fulfill(content_type="text/html; charset=utf-8",
                              body='<a href="/cnki" target="_blank">CNKI中国知网</a>'))
        self.pg.context.route("**/cnki", lambda r: r.fulfill(content_type="text/html; charset=utf-8",
                              body='<a href="/advanced">高级检索</a>'))
        self.pg.context.route("**/advanced", lambda r: r.fulfill(content_type="text/html; charset=utf-8",
            body="""<div class="input-box"><span data-value="LY"></span><input type="text"></div>
                  <label onclick="document.querySelector('.btn-search').disabled=false">测试刊(专辑)</label>
                  <input type="button" disabled class="btn-search" onclick="location.href='/result'">"""))
        self.pg.context.route("**/result", lambda r: r.fulfill(content_type="text/html; charset=utf-8",
                              body="共找到 6,513 条"+LIST))
        with patch.object(a, "VPN_HOME", "https://offline.test/home"):
            self.s.connect()
            self.assertEqual(self.s.search("测试刊（专辑）", False), 6513)
            self.assertEqual(len(self.s.prepare(6000)),50)

    def test_collection_suffix_requires_exact_match(self):
        self.pg.set_content("""<div class="input-box"><span data-value="LY"></span><input type="text"></div>
            <label onclick="window.selected='wrong'">测试刊年鉴</label>
            <label onclick="window.selected='right'">测试刊</label>
            <input class="btn-search" type="button" onclick="document.body.append('暂无数据')">""")
        real_wait = self.s.wait
        with patch.object(self.s, "wait", side_effect=lambda probe, msg, *args, **kw: real_wait(probe, msg, 0.3, **kw)):
            with self.assertRaises(a.MissingSource):
                self.s.search("测试刊(集刊)", False)
        self.assertIsNone(self.pg.evaluate("window.selected"))

    def test_search_waits_for_overlay_and_skips_hidden_button(self):
        self.pg.set_content("""<div class="input-box"><span data-value="LY"></span><input type="text"></div>
            <input class="btn-search" hidden>
            <label onclick="mask.hidden=false; setTimeout(()=>mask.remove(),1000)">人权</label>
            <input class="btn-search" type="button" onclick="window.calls++; document.body.append('暂无数据')">
            <div id="mask" hidden style="position:fixed; inset:0; background:white"></div>
            <script>window.calls=0</script>""")
        self.assertEqual(self.s.search("人权", False), 0)
        self.assertEqual(self.pg.evaluate("window.calls"), 1)

    def test_search_tab_leaves_source_menu(self):
        self.pg.set_content("""<div class="input-box"><span data-value="LY"></span>
            <input id="source" type="text" onblur="mask.hidden=true"></div>
            <label onclick="source.focus(); mask.hidden=false">人权</label>
            <input class="btn-search" type="button" onclick="window.calls++; document.body.append('暂无数据')">
            <div id="mask" hidden style="position:fixed; inset:0; background:white"></div>
            <script>window.calls=0</script>""")
        with patch.object(a, "SEARCH_READY_TIMEOUT", 0.3):
            self.assertEqual(self.s.search("人权", False), 0)
        self.assertEqual(self.pg.evaluate("window.calls"), 1)
        self.beep.assert_not_called()

    def test_search_manual_clear_overlay(self):
        self.pg.set_content("""<div class="input-box"><span data-value="LY"></span><input type="text"></div>
            <label tabindex="0" onclick="mask.hidden=false; setTimeout(()=>mask.remove(),1600)">人权</label>
            <input class="btn-search" type="button" onclick="window.calls++; document.body.append('暂无数据')">
            <div id="mask" hidden style="position:fixed; inset:0; background:white"></div>
            <script>window.calls=0</script>""")
        with patch.multiple(a, SEARCH_READY_TIMEOUT=0.3, SEARCH_MANUAL_TIMEOUT=4):
            self.assertEqual(self.s.search("人权", False), 0)
        self.assertEqual(self.pg.evaluate("window.calls"), 1)
        self.beep.assert_called_once()
        self.assertGreater(self.s.stats.wait_seconds, 0)
        self.assertIsNone(a.VERIFYING)

    def test_search_manual_click_waits_for_delayed_result(self):
        self.pg.set_content("""<div class="input-box"><span data-value="LY"></span><input type="text"></div>
            <label tabindex="0" onclick="mask.hidden=false; setTimeout(()=>{mask.remove();submit.click()},1600)">人权</label>
            <input id="submit" class="btn-search" type="button" onclick="window.calls++;
                setTimeout(()=>document.body.insertAdjacentHTML('beforeend',
                  '共找到 1 条<table><tr><td><input class=cbItem type=checkbox></td></tr></table>'),700)">
            <div id="mask" hidden style="position:fixed; inset:0; background:white"></div>
            <script>window.calls=0</script>""")
        with patch.multiple(a, SEARCH_READY_TIMEOUT=0.3, SEARCH_MANUAL_TIMEOUT=4):
            self.assertEqual(self.s.search("人权", False), 1)
        self.assertEqual(self.pg.evaluate("window.calls"), 1)
        self.beep.assert_called_once()

    def test_search_manual_navigation(self):
        self.pg.context.route("**/manual-result", lambda r: r.fulfill(
            content_type="text/html; charset=utf-8", body="共找到 501 条"+LIST))
        self.pg.set_content("""<div class="input-box"><span data-value="LY"></span><input type="text"></div>
            <label tabindex="0" onclick="mask.hidden=false; setTimeout(()=>{mask.remove();submit.click()},1600)">人权</label>
            <input id="submit" class="btn-search" type="button" onclick="location.href='/manual-result'">
            <div id="mask" hidden style="position:fixed; inset:0; background:white"></div>""")
        with patch.multiple(a, SEARCH_READY_TIMEOUT=0.3, SEARCH_MANUAL_TIMEOUT=4):
            self.assertEqual(self.s.search("人权", False), 501)
        self.assertTrue(self.pg.url.endswith("/manual-result"))

    def test_search_manual_source_changed_is_not_exported(self):
        self.pg.set_content("""<div class="input-box"><span data-value="LY"></span><input id="source" type="text"></div>
            <label tabindex="0" onclick="mask.hidden=false; setTimeout(()=>{source.value='其他刊';mask.remove()},1600)">人权</label>
            <input class="btn-search" type="button" onclick="window.calls++">
            <div id="mask" hidden style="position:fixed; inset:0; background:white"></div>
            <script>window.calls=0</script>""")
        with patch.multiple(a, SEARCH_READY_TIMEOUT=0.3, SEARCH_MANUAL_TIMEOUT=4):
            with self.assertRaisesRegex(a.BatchError, "来源发生变化"):
                self.s.search("人权", False)
        self.assertEqual(self.pg.evaluate("window.calls"), 0)

    def test_search_persistent_overlay_records_blocker_and_skips(self):
        self.pg.set_content("""<div class="input-box"><span data-value="LY"></span><input type="text"></div>
            <label tabindex="0" onclick="mask.hidden=false">人权</label>
            <input class="btn-search" type="button" onclick="window.calls++">
            <div id="mask" hidden style="position:fixed; inset:0; background:white"></div>
            <script>window.calls=0</script>""")
        with patch.multiple(a, SEARCH_READY_TIMEOUT=0.3, SEARCH_MANUAL_TIMEOUT=0.3):
            with self.assertRaisesRegex(a.BatchError, "遮挡：div#mask"):
                self.s.search("人权", False)
        self.assertEqual(self.pg.evaluate("window.calls"), 0)
        self.assertIsNone(a.VERIFYING)

    def test_truncated_title(self):
        self.pg.evaluate("""() => {
            const link=document.querySelector('td.name a');
            link.innerText='测试题名…'; link.title='测试题名全文';
        }""")
        self.assertEqual(self.s.prepare(501)[0], "测试题名全文")

    def test_prepare_waits_for_delayed_page_size_menu(self):
        self.pg.evaluate("""() => {
            const menu=document.querySelector('#perPageDiv');
            menu.style.display='none';
            menu.innerHTML='<button class="sort-default">20</button><li data-val="50"><a>50</a></li>';
            [...document.querySelectorAll('tbody tr')].slice(20).forEach(tr=>tr.remove());
            menu.querySelector('a').onclick=()=>{render(1);menu.querySelector('button').innerText='50'};
            setTimeout(()=>menu.style.display='',800);
        }""")
        self.assertEqual(len(self.s.prepare(501)),50)

    def test_prepare_waits_for_hover_option(self):
        self.pg.evaluate("""() => {
            const menu=document.querySelector('#perPageDiv');
            menu.style.display='none';
            menu.innerHTML='<button class="sort-default">20</button><li style="display:none"><a>50</a></li>';
            [...document.querySelectorAll('tbody tr')].slice(20).forEach(tr=>tr.remove());
            menu.querySelector('a').onclick=()=>{render(1);menu.querySelector('button').innerText='50'};
            menu.style.display='';
            menu.querySelector('button').onmouseenter=()=>setTimeout(()=>menu.querySelector('li').style.display='',350);
            menu.querySelector('button').onclick=()=>menu.querySelector('li').remove();
        }""")
        self.assertEqual(len(self.s.prepare(501)),50)

    def test_checkbox_and_link_paper_ids(self):
        self.pg.evaluate("""() => {
            document.querySelector('.cbItem').value='CJFQ!SXSD202606001!1';
            document.querySelectorAll('td.name a')[1].href='/a?dbcode=CJFQ&filename=SXSD202606001';
        }""")
        state = self.s.ready(501, 1)
        self.assertEqual(state["ids"][0], ["SXSD202606001","","",""])
        self.assertEqual(state["ids"][0],state["ids"][1])
        self.assertIsNone(state["ids"][2])

    def test_selected_count_alone_is_not_enough(self):
        self.pg.evaluate("selectCount.innerText='50'")
        result = self.pg.evaluate(a.ROWS_JS, [501, 1, 50, False, 50, True])
        self.assertFalse(result["ready"])

    @patch.object(a, "PAGE_INTERVAL", 0)
    @patch.object(a, "SELECTION_SETTLE", 0.4)
    def test_selection_waits_for_late_checkbox_update(self):
        self.pg.evaluate("""() => {
            const original=selectAll;
            selectAll=()=>{original(); const box=document.querySelector('.cbItem');
              setTimeout(()=>box.checked=false,100);
              setTimeout(()=>{box.checked=true;window.settled=true},350)};
        }""")
        self.assertEqual(len(self.s.select(1,50,50)),50)
        self.assertTrue(self.pg.evaluate("window.settled"))

    @patch.object(a, "PAGE_INTERVAL", 0)
    @patch.object(a, "SELECTION_SETTLE", 0.15)
    def test_selection_waits_for_pending_request(self):
        observed = []
        def ack(route):
            observed.append(bool(self.s.selection_requests))
            time.sleep(0.35)
            route.fulfill(body="ok")
        self.pg.route("**/ack", ack)
        self.pg.evaluate("""() => {
            const original=selectAll;
            selectAll=()=>{original();fetch('/ack').then(()=>window.acknowledged=true)};
        }""")
        self.assertEqual(len(self.s.select(1,50,50)),50)
        self.assertEqual(observed,[True])
        self.assertTrue(self.pg.evaluate("window.acknowledged"))
        self.assertFalse(self.s.selection_requests)

    @patch.object(a, "PAGE_INTERVAL", 0)
    @patch.object(a, "SELECTION_SETTLE", 0.05)
    def test_missing_select_all_falls_back_to_verified_individual_clicks(self):
        self.pg.evaluate("""() => {selectCheckAll1.remove();
            [...document.querySelectorAll('tbody tr')].slice(2).forEach(tr=>tr.remove())}""")
        self.assertEqual(self.s.select(1,2,2),["题名1","题名2"])
        self.assertEqual(self.pg.evaluate("clicks"),[1,2])

    @patch.object(a, "PAGE_INTERVAL", 0)
    @patch.object(a, "SELECTION_SETTLE", 0.1)
    def test_select_missing_uses_exact_positions_and_titles(self):
        titles = [f"题名{i}" for i in range(1,101)]
        self.s.pick_missing(501,1,titles[:50],[0,3,49],0)
        self.s.goto(1,2,501,3)
        self.s.pick_missing(501,2,titles[50:],[0,49],3)
        self.assertEqual(self.pg.evaluate("selected"),[1,4,50,51,100])
        self.assertEqual(self.pg.evaluate("clicks"),[1,4,50,51,100])

    @patch.object(a, "PAGE_INTERVAL", 0)
    @patch.object(a, "SELECTION_SETTLE", 0.05)
    def test_supplement_across_pages(self):
        with TemporaryDirectory(dir=Path.cwd()) as folder:
            root = Path(folder)
            master = root/"CNKI_甲.xls"
            write_part(master,[i for i in range(1,102) if i not in (2,53)])
            self.s.adv = "local"
            with patch.object(a, "OUT", root), patch.object(self.s, "search", return_value=501), patch.object(
                    self.s, "download", side_effect=lambda path: write_part(path,self.pg.evaluate("selected"))):
                a.supplement(self.s, "甲", 101, master)
            self.assertEqual(self.pg.evaluate("clicks"), [2,53])
            self.assertEqual(len(cm.parse(master)["rows"]),101)

    def test_download_reuses_same_named_window_same_url(self):
        self.pg.evaluate("""() => {
            const a = document.querySelector('[exporttype]');
            a.onclick = () => setTimeout(() => window.open('/export','cnkiExport'), 350);
        }""")
        with self.pg.expect_popup() as popup:
            self.pg.evaluate("() => {window.open('/export','cnkiExport')}")
        old = popup.value
        old.wait_for_selector("#litoexcel")
        old.evaluate("() => {window.downloadXls=()=>{throw Error('stale')}}")
        with TemporaryDirectory(dir=Path.cwd()) as folder:
            path = Path(folder)/"test.xls"
            self.s.download(path)
            self.assertEqual(path.read_bytes(), b"ok")
            self.assertTrue(old.is_closed())

    def test_download_ignores_unmodified_export_tab(self):
        stale = self.pg.context.new_page()
        stale.goto("https://offline.test/export")
        with TemporaryDirectory(dir=Path.cwd()) as folder:
            path = Path(folder)/"test.xls"
            self.s.download(path)
            self.assertEqual(path.read_bytes(), b"ok")
            self.assertFalse(stale.is_closed())
            self.assertEqual(stale.locator("input:checked").count(), 0)

    def test_download_named_fields_and_text_xls(self):
        content = EXPORT.replace("id=\"litoexcel\"", "").replace("name=\"newdefine_selfFiledList\"", 'aria-label="Title-题名"')
        self.pg.context.route("**/export", lambda route: route.fulfill(
            content_type="text/html; charset=utf-8", body=content))
        with TemporaryDirectory(dir=Path.cwd()) as folder:
            path = Path(folder)/"test.xls"
            self.s.download(path)
            self.assertEqual(path.read_bytes(), b"ok")

    def test_export_verification(self):
        self.pg.context.route("**/export", lambda route: route.fulfill(
            content_type="text/html; charset=utf-8",
            body=EXPORT + """<div id="verify">请完成安全验证</div>
                 <script>setTimeout(()=>verify.remove(),900)</script>"""))
        with TemporaryDirectory(dir=Path.cwd()) as folder:
            path = Path(folder)/"test.xls"
            self.s.download(path)
            self.assertEqual(path.read_bytes(), b"ok")
        self.assertEqual(self.s.stats.verifications, 1)
        self.assertEqual(len(self.s.ctx.pages), 1)

    @patch.object(a,"PAGE_INTERVAL",0)
    def test_direct_jump(self):
        self.pg.evaluate("""() => {
            const div=document.createElement('div');
            div.className='pagesnums';
            div.innerHTML='<input id="pageInput"><button onclick="turn(+pageInput.value)">跳转</button>';
            document.body.append(div);
            document.querySelector('#PageNext').remove();
        }""")
        self.s.goto(1,11,501,0)
        self.assertEqual(self.pg.evaluate("+curPageHid.value"),11)

    def test_http_limit(self):
        self.pg.route("**/busy", lambda route: route.fulfill(status=429, body="slow"))
        self.pg.goto("https://offline.test/busy")
        with self.assertRaisesRegex(a.PauseQueue, "429"):
            self.s.guard()

    def test_limits(self):
        self.pg.evaluate("alert('不能超过500个')")
        with self.assertRaises(a.BatchError):
            self.s.guard()
        self.pg.set_content("操作过于频繁")
        with self.assertRaises(a.PauseQueue):
            self.s.guard()
        self.pg.evaluate("alert('访问受限')")
        with self.assertRaises(a.PauseQueue):
            self.s.guard()


if __name__ == "__main__":
    unittest.main()
