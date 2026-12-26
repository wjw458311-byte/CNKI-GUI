"""解析知网 HTML 格式的 XLS，总表按刊名归并、去重、排序。"""
import os
import re
import sys
import time
from collections import Counter
from html import escape, unescape
from pathlib import Path
from tempfile import NamedTemporaryFile

if sys.stdout and hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")


def output_dir():
    env = os.environ.get("CNKI_OUT", "").strip()
    if env:
        return Path(env)
    for directory in (Path("D:/python/CNKI"), Path("D:/浏览器下载")):
        if directory.is_dir():
            return directory
    return Path.home() / "Downloads" / "CNKI下载"


SRC = output_dir()
DST = max((d for d in SRC.glob("期刊下载_20*") if d.is_dir()),
          default=SRC / time.strftime("期刊下载_%Y%m%d"))
CAP = 6000
HEAD_HTML = "<html xmlns:o='urn:schemas-microsoft-com:office:office' xmlns:x='urn:schemas-microsoft-com:office:excel' xmlns='http://www.w3.org/TR/REC-html40'><head><style>table td,th{vnd.ms-excel.numberformat:@;text-align: center;} table th{color:red}</style><title></title><meta http-equiv='Content-Type' content=\"text/html; charset=utf-8\"></head><body><table cellspacing='0' border='1'>     "
TAIL_HTML = "\n\n </table></body></html>"

ALIAS = {
    "外国教育资料": "全球教育展望",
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

def norm(s):
    return re.sub(r"\s+", "", (s or "").replace("（", "(").replace("）", ")"))

def parse(path, info=None):
    """读取知网的 HTML 表格；可选诊断只返回结构和数量，不返回网页正文。"""
    if info is None:
        info = {}
    raw = Path(path).read_bytes()
    info["bytes"] = len(raw)
    encodings = ("utf-16",) if raw.startswith((b"\xff\xfe", b"\xfe\xff")) else ("utf-8-sig", "gb18030")
    for enc in encodings:
        try:
            s = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        info["issue"] = "文件编码无法识别"
        return None
    trs = list(re.finditer(r"<tr\b[^>]*>[\s\S]*?</tr>", s, re.I))
    info["table_rows"] = max(len(trs) - 1, 0)
    if len(trs) < 2:
        info["issue"] = "未找到题录表格"
        return None
    rows = []
    for t in trs[1:]:
        cs = [unescape(re.sub(r"<[^>]+>", "", x)).strip() for x in re.findall(r"<td\b[^>]*>([\s\S]*?)</td>", t.group(0), re.I)]
        cs = [re.sub(r"\s+", " ", c) for c in cs]
        if len(cs) < 17:
            info["issue"] = f"第 {len(rows)+1} 条仅有 {len(cs)} 列"
            return None
        rows.append(cs)
    return {"rows": rows, "prefix": s[:trs[0].end()], "suffix": s[trs[-1].end():]}

def keyof(r):
    return "\x01".join(c for i, c in enumerate(r) if i != 16)

def canon_of(rows):
    c = Counter()
    for r in rows:
        c[ALIAS.get(norm(r[4]), norm(r[4]))] += 1
    return c.most_common(1)[0][0] if c else "未知"


def safe(name):
    return re.sub(r'[\\/:*?"<>|]', "_", name)


def atomic_write(path, text):
    f = NamedTemporaryFile(dir=path.parent, delete=False, mode="w",
                           encoding="utf-8", suffix=".tmp")
    tmp = Path(f.name)
    try:
        with f:
            f.write(text)
        # Windows 上刚关闭的文件可能仍被短暂占用。
        for delay in (0, 0.1, 0.3, 0.6):
            if delay:
                time.sleep(delay)
            try:
                tmp.replace(path)
                break
            except PermissionError:
                if delay == 0.6:
                    raise
    finally:
        tmp.unlink(missing_ok=True)


def write_master(path, template, rows):
    prefix, suffix = template["prefix"], template["suffix"]
    if "<html" not in prefix.lower():
        prefix = HEAD_HTML + prefix
    if "</html>" not in suffix.lower():
        suffix += TAIL_HTML
    rows.sort(key=lambda row: row[7], reverse=True)
    body = "\n".join("<tr><td>" + "</td><td>".join(escape(c, quote=False) for c in row)
                     + "</td></tr>" for row in rows)
    atomic_write(path, f"{prefix}\n{body}\n{suffix}")


def main():
    # 保留自动导出的断点文件，手工合并不能消费尚未完成的批次。
    files = sorted(f for f in SRC.glob("CNKI-*.xls")
                   if not f.name.lower().startswith("cnki-gap-"))
    if not files:
        print(f"{SRC} 没有待合并的手工导出文件（自动导出的分件由原任务继续处理）。")
        return 0
    groups = {}
    for path in files:
        data = parse(path)
        if not data:
            print(f"跳过无法解析的文件 {path.name}")
            continue
        canon = canon_of(data["rows"])
        if any(ALIAS.get(norm(r[4]), norm(r[4])) != canon for r in data["rows"]):
            print(f"存在多个来源，保留文件待确认 {path.name}")
            continue
        groups.setdefault(canon, []).append((path, data))

    DST.mkdir(parents=True, exist_ok=True)
    counts = {}
    for canon, items in groups.items():
        master = DST / f"CNKI_{safe(canon)}.xls"
        old = parse(master) if master.exists() else {"rows": []}
        if not old:
            print(f"无法读取旧总表，保留分件 {master}")
            continue
        unique = {}
        for data in [old, *(d for _, d in items)]:
            for row in data["rows"]:
                if ALIAS.get(norm(row[4]), norm(row[4])) == canon:
                    row[4] = canon
                unique.setdefault(keyof(row), row)
        try:
            write_master(master, items[0][1], list(unique.values()))
        except OSError as exc:
            print(f"写入失败，保留分件 {exc}")
            continue
        for path, _ in items:
            try:
                path.unlink()
            except OSError as exc:
                print(f"分件未删除 {exc}")
        counts[canon] = len(unique)
        print(f"{canon} 合并 {len(items)} 个文件，去重后 {len(unique)} 条")
    if counts and "--nocheck" not in sys.argv:
        from cnki_all import check_totals
        check_totals(counts)
    return 0


if __name__ == "__main__":
    sys.exit(main())
