# CNKI 导出脚本 · 交接给 Codex 的问题总结（2026-12-25）

## 0. 一句话
目标是自动把知网某刊的全部题录（每刊上限6000条）导成一张 Excel 总表。主流程能跑、已验证多本完成；**目前的顽疾：第一轮「按页分窗」导出时窗口之间会重叠（每窗开头早一页、重复上一窗最后 50 条），去重后条数不够 → 触发又慢又费时的「第二轮抓列表+按年补录」。** 用户希望根治，不要再第二轮。

## 1. 环境 / 路径
- Windows；python: `C:/Users/25597/anaconda3/python.exe`（3.14，有 playwright、tkinter）；GUI 用 `pythonw.exe` 同目录；Edge: `C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe`。
- 仓库（git）：`D:/python/CNKI/cnki-repo/`，文件：cnki_all.py（核心）、cnki_merge.py（解析/合并/ALIAS）、CNKI_GUI.py（tkinter 界面：输入刊名 开始导出/停止/清缓存/批量跑清单…）、打开界面.bat、一键导出.bat（命令行版）、合并CNKI.bat；`.venv`、`edge_profile_copy/`（Edge 持久配置，登录态在里面）、`key.txt`（**含学校 VPN 的用户名/密码两行** `用户名：…` / `密码：…`，gitignore，**不能上传**）。
- git remote: origin=https://github.com/wjw458311-byte/CNKI-GUI.git , gitee=https://gitee.com/wujun-jun/cnki.git，branch master。最后一次 push 的 commit `4618648`；**之后所有修改都还没提交**（用户要求：要推才推）。git 操作用 env `{...process.env, USERPROFILE:"C:\\Users\\25597", HOME:"C:\\Users\\25597"}`。
- 数据目录：`D:/python/CNKI/` 下 `期刊下载_20261225/`（今日总表，CNKI_<刊名>.xls）、`期刊下载_20261224/`（旧 26 张）；分件 `D:/python/CNKI/CNKI-gap-<刊名>-p<起始页>.xls` 与 `…-<年份>.xls` 放根目录；完成名单 `D:/python/CNKI/_已完成_期刊.txt`（每行一刊名，**已在里面的刊 run() 开头直接 return，不开浏览器**，现 26 本）。
- 清单：`D:/研一文献/知网期刊_分4份/第3份.txt`（共 173 本，带编号，批处理 read_journal_list 去编号）。启动批量：`pythonw CNKI_GUI.py --list <清单>`。

## 2. 主流程（cnki_all.py）
`run(j)`：`sync_playwright()` → `boot()`（launch_persistent_context 用 edge_profile_copy，PAGE=首页）→ `ensure_vpn()` → `call(do_search, j)` 得总数 t → `target=min(t,6000)` → 窗口循环 `start=1,11,21,…`：`export_window(j,start,reuse=…)`（每窗 500 条 =10 页×每页50）→ `merge_out(True)` 去重并进总表 → 若 n<target：`fetch_list(j,target)` 抓列表按年比对得「缺的年份」→ 对每个缺年 `export_year(j,y)` → 再 merge → 最多几轮 → `sort_master` → n>=target 则清分件 + `_mark_done(j)`。

关键函数：
- `do_search(journal, year=None)`：goto ADV（=VPN 版高级检索 URL）→ 填 文献来源 → 点联想 label → （year：给 `#datebox0/#datebox1` 赋 y-01-01 / y-12-31 + dispatch input，**赋完读回确认**）→ 点 `input.btn-search` → 等 `#selectCheckAll1` → 正则「共找到 N 条」。
- `select_upto(want)`：当前页 `input.cbItem` 全勾→读 `#selectCount`；`want=min(want,500)`（知网一次最多选 500，超了会 alert「不能超过500个,若要重新选择,请按清除按钮…」）；不够则 `_next_page()`（点 `#PageNext`，轮询 `#curPageHid`(curpage()) 等页码真变 80×300ms≈24s，再等行变）；到末页（无 #PageNext）多等 4 轮、每轮再点勾并复读计数。
- `goto_page(target)`：跳页。读 `div.pagesnums a[data-curpage]` 里 ≤target 的最大值 click，否则点 #PageNext；每轮 wait 1200ms。跳到后：等第一行题名 `_sig()` 变；再试图用「行号」校准：`_seq()` 取首行 innerText 开头数字，应 == (target-1)*50+1，不对点 #PageNext。**（校准日志从未出现）**
- `clear_sel()`：点页面「清除」按钮（清空已选）。**怀疑它会顺带把列表页重置回第 1 页**。
- `export_window(j,start,reuse)`：`out=CNKI-gap-j-p<start>.xls`；已存在→"已有"；最多 3 次：`reuse` 且有 `_LAST_TOTAL` 就不重新检索（t=上次总数）→ `set_per50()` → `clear_sel()` → `goto_page(start)` → `want=min(500,max(0,t-(start-1)*50))` → `cnt=select_upto(want)` → `cnt<want` → 打警告 continue 重来这一窗 → `export_xls(out)` → 读回文件行数 nrow<want 且 ≥20 → 删掉重来 → `return "OK %d条"%cnt`。
- `export_xls(path)` / `_open_export()` / `_new_page()`：`_open_export` 先找 CTX.pages 里 URL 含 `/dm8/manage/export` 的页复用；否则 JS 点 `a[exporttype=selfDefine]` → `_new_page(before,20)`（等新页 或 PAGE.url 变 export/manage）；再 hover「导出与分析→导出文献」。拿到导出页 ep 后：等 `input[name=newdefine_selfFiledList]` 出现→全选 13 字段→`#litoexcel` click → `expect_download`(8s) → save_as。**finally：现在改成 `if not same_page: ep.close()`（导出完关文献管理中心）；else 成功就 `ep.go_back()`**。
- `export_year(j,y)`：out=…-<年>.xls 存在→"已有"；最多 3 次：`t=do_search(j,year=y)`；`t==0`→"无数据"；**`t>500`→log「年份没生效」→ continue 重试**；`set_per50(); clear_sel(); cnt=select_upto(t)`；export_xls → "OK cnt/t"。
- `merge_out(keep)`：读 OUT 下 `CNKI-*.xls`，按 `_CUR_JOURNAL`（= run 里的刊名 j）归组，读旧 master + 分件，`CM.keyof(row)`（除第17列『操作/下载』以外全列拼接）去重，**写回时把「文献来源」列(第5列,index4)统一改成 canon 刊名**；写 master `DST/CNKI_<canon>.xls`；keep=False 删分件。返回 [(canon,文件数,原始,去重后)]。
- `sort_master` 按发表日期新→旧；`fetch_list(j,target)` 抓列表(td.name a / td.date) 每页 50，`已抓 N / target` 打印；`ensure_vpn()`：goto `https://vpn2.qhnu.edu.cn/login` → 点「CAS统一身份认证登录」→ 填 `#username/#password`（从 key.txt 读）→ 登录 → 门户页点「CNKI中国知网」链接（新 tab）→ 点「高级检索」→ `globals()["ADV"]=pg2.url; PAGE=pg2`；`_VPN_ADV_URL` 缓存，每本刊 `run()` 开头清 None（每刊重走）。ADV 默认 `https://kns.cnki.net/kns8s/AdvSearch`，VPN 版形如 `https://vpn2.qhnu.edu.cn/https/777.../kns8s/AdvSearch`（**URL 里可能带 `?captchaId=<uuid>` —— 不能因为 URL 含 captcha 就判定验证**，现在 looks_like_verify 只看 URL path 是否含 /verify 或 /captcha）。
- 验证：`looks_like_verify(pg)` 置 `LAST_VERIFY_PAGE`；`call(fn,*args)` except NeedVerify：`VERIFY_COUNT+=1` → log「先等 1 分钟」逐秒 check_stop + 看 `looks_like_verify(LAST_VERIFY_PAGE)` 是否消失（消失→continue 继续）→ 不消失：`clear_cache(); boot(); _VPN_ADV_URL=None` → `RECOVER_WAIT=600` 秒（逐秒 check_stop）→ `ensure_vpn()` → continue。
- `clear_cache(reason)`：`CTX.close()` → 删 `UD/CACHE_DIRS`（Profile 1/Cache, Code Cache, GPUCache, DawnGraphiteCache, DawnWebGPUCache, Service Worker, GPUCache, ShaderCache, GPUPersistentCache, Crashpad——**Session Storage 已从列表去掉，保 VPN 登录态**）→ 打印释放 MB。`run()` 的 `finally` 里 CTX.close() 后自动 clear_cache（每本刊结束自动清）；run() 开头若 `_cache_mb()>50` 先清一次。`_cache_mb()` 计算这些目录总 MB。
- `run()` 里 do_search 首次异常 → 重新 ensure_vpn 再试一次。

## 3. 已做过的主要修复（按时间）
1. 学校 WebVPN 自动登录（CAS：点按钮→#username/#password→登录→CNKI→高级检索），每刊重走拿新 URL。
2. 误判验证修复：看 path 不看 query（`?captchaId=`）。
3. 「验证 → 1 分钟没人处理 → 关浏览器清缓存 → 休息 10 分钟 → 重走 VPN」。
4. 每刊结束自动清缓存 + 启动前>50MB 先清 + CACHE_DIRS 去掉 Session Storage。
5. `_已完成_期刊.txt` 完成名单：run() 开头 if j in _load_done(): return；完成(清理分件)时 `_mark_done(j)`。
6. ALIAS（cnki_merge.py）把曾用名并回刊名，merge_out 时 `_CUR_JOURNAL or canon_of()`，并把来源列统一改成 canon。历史 39 张表已刷过。
7. OUT=D:/python/CNKI（优先），DST=`_pick_dst()` 取 `OUT.glob("期刊下载_20*")` 名字最大的（按名排序，不按 mtime），没有就 `期刊下载_%Y%m%d`。
8. select_upto 大改：wait page change（原 1.2s 死等 → 页码真变）、末页多等；上限 500。
9. export_year：日期框读完确认、t>500 重试；export_window：cnt<want 或导出文件行数<want → 重来该窗。
10. goto_page：到页后等 `_sig()` 变化 + `_seq()` 行号校准（**校准目前不起作用/从未打印**）。
11. export_xls finally：关文献管理中心页 or go_back。曾试过「上一窗结束的页面直接 _next_page 不跳页」，后又撤。

## 4. 未解决的 bug（核心，交给 Codex）
**现象：窗口重叠/漏条。** 例：全球教育展望（总数 6513→target 6000）。12 个窗口文件 p1,p11,…,p111 每个正好 500 行，但去重后 union 只有 5450。
实测：`p11 的前 50 行 == p1 的最后 50 行，逐行完全一致`。即每个窗口的起点比预期早 50 条（早一页）。日期也可证：p1 覆盖 2026-11-15→2022-10-10；p11 起点 2023-03-10（比 p1 结尾更新）→ 回退了约 50 条。去重后每窗只新增 450/350 等，所以越往后越不够（union 5450<6000）→ 只好进第二轮（fetch_list 6000 行，几分钟 + 逐年补）。

**已知线索（重要）：**
- Edge 页面实测（当时 29/120 页）：行号 1401 起、每页 50 → 行号 = (页-1)*50+1（序号在每行第一个位置，`tr` 的 innerText 开头就是数字，可用 `re.match(r"\s*(\d+)", tr.innerText)` 读）。列表排序「发表时间↓」。
- 加过一条诊断分支（其实 `_next_page()` 顺翻）：窗口 p1 结束时日志「接着翻页后行号是 51（应为 501）→ 用 goto_page 校正」→ 说明**那一刻列表页面在第 1 页**。
- 用户明确说：**导出后把「文献管理中心」关掉就行，高级检索页还在原来那一页（不会回第 1 页）**。→ 我们已改成导出后 `ep.close()` / `go_back()`；但这之后重跑仍重叠 450/500。
- 怀疑点（未验证）：每窗开头的 `clear_sel()`（点页面「清除」）可能让 CNKI 列表**重载回第 1 页**（已选清零同时页码回 1）；也可能 `goto_page(11)` 从第 1 页点 pager 的 data-curpage 链接/PageNext 落到的是第 10 页（而 curpage() 的 #curPageHid 已读成 11，所以退出循环）；`_seq()` 的行号校准代码写了但从未打印过「页码到 11 了但行号是 …」，说明 `_seq()` 取到 0 或判断没跑到。
- 未看过的算子：`set_per50()`（选每页 50），`clear_sel()` 具体实现，`do_search` 之后/导出之后 CTX.pages 里是否多出「文献管理中心」页、PAGE 是否被换过。

## 5. 复现 / 现场
- 界面仍在跑（PID 最后 4648），跑的是 --list 第3份.txt：前面 26 本完成名单秒跳，到第 24/170《全球教育展望》开始第一轮（之前删过它的 master 和 gap 重跑）。要看最新现场：截图 CNKI_GUI 窗口（cua），或看 `D:/python/CNKI/CNKI-gap-全球教育展望-p*.xls` 及根目录有无其它 gap。
- 想要干净复现一本：停 GUI & Edge（`tasklist`/`taskkill /PID … /T /F`；Edge 匹配命令行含 `edge_profile_copy` 的 msedge.exe）→ 删该刊的 `CNKI-gap-<刊名>-*.xls` 及 `期刊下载_20261225/CNKI_<刊名>.xls` → 确保它不在 `_已完成_期刊.txt` → 再 `pythonw CNKI_GUI.py --list …`（跳过已完成后到它）。
- 其它数据：`期刊下载_20261225/` 约 40+ 张表（齐鲁学刊 6000、情报科学 6028、求是学刊 6008、旗帜 7271、清华大学教育研究 4016、欧洲研究 3377…）；已完成的都进 `_已完成_期刊.txt`。

## 6. 注意 / 坑
- 知网：单次检索最多翻 6000 条；单次勾选上限 500（超了 alert「不能超过500个,若要重新选择,请按清除按钮,再进行选取操作」，我们 `_accept_dialogs` 会自动 accept 并 log「（自动确认弹窗：…）」）；每页条数用 `set_per50()` 设成 50；验证类型有滑块/点选文字。
- 同刊有曾用名（如 教育研究通讯→清华大学教育研究、紫光阁→旗帜、西欧研究→欧洲研究 等，表在 cnki_merge.py ALIAS）。合并时来源列统一为刊名。
- 合并是全 OUT 目录扫描 `CNKI-*`（gap 分件 + **注意 OUT 下没有其它 CNKI-* 文件**）。
- 用户偏好：话少、直接做；不要随便 git commit/push（问过才推）；key.txt 不能上传（已在 .gitignore:`key.txt`,`_key.txt`）；之前用 `git add -A` 误传过 key 已轮换。
- 之前已解决的小坑：VPN 版 URL 的 `?captchaId=`、VPN 登录页默认不是账号登录（要「CAS统一身份认证登录」按钮）、`_api_key()` 找 sk- 行（现在 key.txt 没有 sk- 行，视觉 solver 已删除不用）。
