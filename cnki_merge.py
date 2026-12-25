# -*- coding: utf-8 -*-
"""
CNKI 题录合并小工具  v2
=====================
作用：把 D:/浏览器下载 里新导出的 CNKI-*.xls（每个 500 条那种），自动
      按刊分组 -> 去重复 -> 合并 -> 写进 期刊下载/CNKI_<刊名>.xls -> 删掉原分件，
      然后联网到知网核对每个刊的总数，打印一张对照表。

用法：双击  合并CNKI.bat     （不想联网核对就加参数 --nocheck）

· 新刊不用登记：刊名是从导出文件的「来源」列里自动读出来的。
· 去重口径：除 URL 列（第 17 列）外，其余各列全相同即算同一条。
· 只有「曾用名/变体」的刊需要写进下面 ALIAS（一般新刊不用管）。
"""
import os, re, sys, time
from collections import Counter
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

SRC = "D:/python/CNKI"
try:
    import glob as _g
    _ds = sorted([d for d in _g.glob(SRC + "/期刊下载_20*") if os.path.isdir(d)], reverse=True)
    DST = _ds[0] if _ds else SRC + "/期刊下载_" + time.strftime("%Y%m%d")
except Exception:
    DST = SRC + "/期刊下载_" + time.strftime("%Y%m%d")
EXE = "C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe"
UD = "D:/研一文献/zotero_import/edge_profile_copy"
ADV = "https://kns.cnki.net/kns8s/AdvSearch"
CHECK = ("--nocheck" not in sys.argv)
CAP = 6000
HEAD_HTML = "<html xmlns:o='urn:schemas-microsoft-com:office:office' xmlns:x='urn:schemas-microsoft-com:office:excel' xmlns='http://www.w3.org/TR/REC-html40'><head><style>table td,th{vnd.ms-excel.numberformat:@;text-align: center;} table th{color:red}</style><title></title><meta http-equiv='Content-Type' content=\"text/html; charset=utf-8\"></head><body><table cellspacing='0' border='1'>     "
TAIL_HTML = "\n\n </table></body></html>"

ALIAS = {
    "图书馆学通讯": "中国图书馆学报",
    "图书馆学通讯(中国图书馆学报)": "中国图书馆学报",
    "北京师范大学学报(人文社会科学版)": "北京师范大学学报(社会科学版)",
    "北京师范大学学报": "北京师范大学学报(社会科学版)",
    "北京师大学报(社会科学版)": "北京师范大学学报(社会科学版)",
    "北京师范大学学报(社会科学)": "北京师范大学学报(社会科学版)",
    "北京师大学报(社会科学)": "北京师范大学学报(社会科学版)",
    "北京师范大学学报(办学经验总结专号)": "北京师范大学学报(社会科学版)",
    "西藏大学学报(社会科学版)": "西藏大学学报(社科版)",
    "西藏民族大学学报(哲学社会科学版)": "西藏民族大学学报(哲社版)",
    "亚太研究": "当代亚太",
    "农业图书情报学刊": "农业图书情报学报",
    "欧洲": "欧洲研究",
    "西欧研究": "欧洲研究",
    "西欧研究(参考资料)": "欧洲研究",
    "教育研究通讯": "清华大学教育研究",
    "紫光阁": "旗帜",
    "农业图书情报": "农业图书情报学报",
}

ENT = [("&lt;", "<"), ("&gt;", ">"), ("&quot;", chr(34)), ("&apos;", chr(39)), ("&amp;", "&"), ("&nbsp;", " ")]

def unesc(t):
    for a, b in ENT:
        t = t.replace(a, b)
    return t

def esc(t):
    return t.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

def norm(s):
    return re.sub(r"\s+", "", (s or "").replace("（", "(").replace("）", ")"))

def parse(path):
    raw = open(path, "rb").read()
    s = None
    for enc in ("utf-8", "gb18030", "gbk"):
        try:
            s = raw.decode(enc); break
        except Exception:
            pass
    if s is None:
        s = raw.decode("utf-8", "ignore")
    trs = list(re.finditer(r"<tr[^>]*>[\s\S]*?</tr>", s, re.I))
    if len(trs) < 2:
        return None
    rows = []
    for t in trs[1:]:
        cs = [unesc(re.sub(r"<[^>]+>", "", x)).strip() for x in re.findall(r"<td[^>]*>([\s\S]*?)</td>", t.group(0), re.I)]
        cs = [re.sub(r"\s+", " ", c) for c in cs]
        if len(cs) >= 17:
            rows.append(cs)
    if not rows:
        return None
    return {"rows": rows, "prefix": s[:trs[0].end()], "suffix": s[trs[-1].end():]}

def keyof(r):
    return "\x01".join(c for i, c in enumerate(r) if i != 16)

def canon_of(rows):
    c = Counter()
    for r in rows:
        c[ALIAS.get(norm(r[4]), norm(r[4]))] += 1
    return c.most_common(1)[0][0] if c else "未知"

def cnki_totals(names):
    out = {n: None for n in names}
    try:
        from playwright.sync_api import sync_playwright
    except Exception as e:
        print("没有 playwright，跳过联网核对：%s" % e)
        return out
    print("")
    print("联网到知网核对总数（会弹出一个窗口，别关它）…")
    try:
        with sync_playwright() as p:
            ctx = p.chromium.launch_persistent_context(UD, executable_path=EXE, headless=False,
                                                       locale="zh-CN", viewport={"width": 1400, "height": 900})
            page = ctx.pages[0] if ctx.pages else ctx.new_page()
            for nm in names:
                try:
                    page.goto(ADV, wait_until="domcontentloaded", timeout=60000)
                    page.wait_for_selector("input.btn-search", timeout=30000)
                    page.wait_for_timeout(700)
                    box = page.locator("div.input-box:has(span[data-value='LY']) input[type=text]").first
                    box.click(); box.type(nm, delay=50)
                    page.wait_for_timeout(2200)
                    page.evaluate("(j)=>{const els=[...document.querySelectorAll('label')].filter(e=>e.offsetParent!==null && e.textContent.trim()===j); if(els.length){els[0].click(); return true;} return false;}", nm)
                    page.wait_for_timeout(500)
                    page.evaluate("()=>{const b=document.querySelector('input.btn-search'); if(b) b.click();}")
                    for _ in range(20):
                        t = page.inner_text("body")
                        m = re.search(r"共找到\s*([0-9,]+)\s*条", t)
                        if m:
                            out[nm] = int(m.group(1).replace(",", "")); break
                        if "暂无数据" in t[:2000]:
                            out[nm] = 0; break
                        page.wait_for_timeout(800)
                    print("   %s -> %s" % (nm, out[nm]))
                except Exception as e:
                    print("   %s -> 查不到（%s）" % (nm, str(e)[:50]))
            ctx.close()
    except Exception as e:
        print("联网核对失败：%s（不影响已合并的结果）" % str(e)[:80])
    return out

def main():
    files = sorted(f for f in os.listdir(SRC)
                   if f.upper().startswith("CNKI-") and f.lower().endswith(".xls"))
    if not files:
        print("没有找到新导出的 CNKI-*.xls（放在 %s 里）" % SRC)
        return 0
    print("找到 %d 个新文件，开始按刊分组…" % len(files))
    groups = {}
    for f in files:
        d = parse(os.path.join(SRC, f))
        if not d:
            print("  [跳过] %s（里面没有表格）" % f)
            continue
        c = canon_of(d["rows"])
        groups.setdefault(c, []).append({"file": f, "rows": d["rows"],
                                         "prefix": d["prefix"], "suffix": d["suffix"]})
    if not os.path.isdir(DST):
        os.makedirs(DST)
    result = []
    bad = []
    for canon in sorted(groups):
        items = groups[canon]
        master = os.path.join(DST, "CNKI_%s.xls" % canon)
        seen = set(); outrows = []
        if os.path.exists(master):
            m = parse(master)
            if m:
                for r in m["rows"]:
                    k = keyof(r)
                    if k not in seen:
                        seen.add(k); outrows.append(r)
        raw_n = 0; new_n = 0
        for it in items:
            raw_n += len(it["rows"])
            for r in it["rows"]:
                k = keyof(r)
                if k in seen:
                    continue
                seen.add(k); outrows.append(r); new_n += 1
        if "<html" not in items[0]["prefix"][:2000].lower():
            items[0]["prefix"] = HEAD_HTML + items[0]["prefix"]
        if "</html>" not in items[0]["suffix"].lower():
            items[0]["suffix"] = items[0]["suffix"] + TAIL_HTML
        body = items[0]["prefix"] + chr(10)
        body += chr(10).join("<tr><td>" + "</td><td>".join(esc(c) for c in r) + "</td></tr>" for r in outrows)
        body += chr(10) + items[0]["suffix"]
        try:
            open(master, "w", encoding="utf-8").write(body)
        except Exception as e:
            print("  [写失败] %s : %s" % (canon, e)); bad.append(canon)
            continue
        left = 0
        for it in items:
            try:
                os.remove(os.path.join(SRC, it["file"]))
            except Exception:
                left += 1
        if left:
            print("  （有 %d 个分件被别的程序占用，删不掉，关掉 WPS/Excel 再跑一次即可）" % left)
        result.append((canon, len(items), raw_n, len(outrows), new_n))
    totals = cnki_totals([r[0] for r in result]) if (CHECK and result) else {}
    print("")
    print("%-30s %4s %7s %7s %7s  %s" % ("刊名", "文件", "行数", "去重后", "知网数", "结论"))
    print("-" * 84)
    for canon, nf, raw_n, n, new_n in result:
        t = totals.get(canon, "NA") if CHECK else "NA"
        if t == "NA" or t is None:
            verdict = "（未核对）"
        elif t > CAP:
            verdict = "OK（知网共 %d，超 %d 上限，只取前 %d）" % (t, CAP, CAP) if n >= CAP else "差 %d 条，要补" % (CAP - n)
        elif t == n:
            verdict = "OK 对上了"
        elif abs(t - n) <= 1:
            verdict = "基本对上（差 %d，多是知网自己重复计数）" % (t - n)
        else:
            verdict = "差 %d 条，要补" % (t - n)
            bad.append(canon)
        print("%-30s %4d %7d %7d %7s  %s" % (canon, nf, raw_n, n, str(t), verdict))
    print("-" * 84)
    if bad:
        print("要留意的刊：%s" % "、".join(sorted(set(bad))))
    else:
        print("都处理完了。")
    return 0

if __name__ == "__main__":
    sys.exit(main())
