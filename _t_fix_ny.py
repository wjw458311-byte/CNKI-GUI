import sys, shutil
sys.path.insert(0, "D:/python/CNKI/cnki-repo")
import cnki_all as A
from pathlib import Path
od = A.DST
# 把被拆出去的两张旧表也当作分件喂进去（它们的来源名经 ALIAS 会归到 学报）
for nm in ["农业图书情报学刊", "农业图书情报"]:
    src = od / ("CNKI_%s.xls" % nm)
    dst = A.OUT / ("CNKI-gap-农业图书情报学报-旧表-%s.xls" % nm)
    if src.exists(): shutil.copyfile(src, dst); print("喂入", src.name)
res = A.merge_out(True)
print("merge_out ->", res)
canon = res[0][0]; master = od / ("CNKI_%s.xls" % canon)
rows = A.CM.parse(str(master))["rows"]
print("合并后:", len(rows), "行  目标 6000")
if len(rows) >= 6000:
    A.sort_master(master)
    for f in list(A.OUT.glob("CNKI-gap-农业图书情报学报*.xls")): f.unlink()
    print("已排序，已清理分件")
    for nm in ["农业图书情报学刊", "农业图书情报"]:
        p = od / ("CNKI_%s.xls" % nm)
        if p.exists(): p.unlink(); print("删掉旧的拆散表", p.name)
rows = A.CM.parse(str(master))["rows"]
by = {}
for r in rows: by[(r[7] or "")[:4]] = by.get((r[7] or "")[:4], 0) + 1
print("最终", len(rows), "行", str(by)[:400])