# 运行、环境与检查点

关键词导出任务记录保存在本批根目录 `keyword-export-task.json`，跨 attempt 重试复用同一记录。记录绑定输入指纹、站点和有序 ASIN，保存提交状态与实际下载链接，恢复时只查询原任务。新任务提交前记录已有同名单任务，避免误用历史导出。独立入口可传 `--keyword-backfill-export-checkpoint` 指定本批记录位置。

下载文件保持原名，Windows 长目录使用扩展路径。先验证完整 Excel，再发布正式文件。AI 找竞品下载得到空文件或损坏文件时，尝试通过项目浏览器请求上下文恢复同一文件，原报告任务继续保留。

关键词中文名称结合商品用途复核。猫砂盆相关常见短语在回填时纠正已确认的“垃圾箱”等误译，英文搜索词、原始导出和搜索链接保持原样。其它语境由当前AI结合市场证据包中的中英文名称核对。

命令均从Skill根目录运行。先读取 `.workflow-state/runtime.json` 的 `python`、`node_modules`，复用其中路径；没有记录时检查当前项目、激活环境及用户指定环境。不要沿用作者路径。PowerShell脚本是UTF-8 BOM编码，兼容Windows PowerShell读取中文。

## 初始化

### 项目专用浏览器硬性门禁

所有 Amazon、卖家精灵、评论、关键词、类目截图和详情页补采只能在[项目专用浏览器](project_browser.md)中执行。运行前必须读取 `.workflow-state/sellersprite/browser-config.json`，同时核对 `profile_dir`、`browser_path`、实际 `port`、`cdp_url`，并检查监听端口进程命令行中的 `--user-data-dir` 与 `profile_dir` 完全一致。普通 Chrome/Edge、Computer Use 普通标签页、未知或猜测的 CDP 端口均不得使用。

若任一核验失败，先停止浏览器业务操作，再运行 `scripts/open_sellersprite_login_browser.ps1 -Site <站点>` 复用或启动正确配置；重新核验通过后才能续跑。项目浏览器关闭后也必须执行该脚本，不能直接重开普通浏览器。端口只响应、URL正确或普通浏览器已登录都不算通过。

首次未提供工作簿时，先领取模板并将 `template_path` 以可点击链接交给用户，说明市场调研A3、竞品分析A1和数据源的填写内容。该步骤仅依赖Windows自带PowerShell，不等Python或Node就绪；重复运行不覆盖已有副本。已给填好的Excel时直接沿用，不要求重填。详见[模板填写说明](模板填写说明.md)。

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\prepare_research_template.ps1 -AsJson
powershell -ExecutionPolicy Bypass -File scripts\check_environment.ps1
powershell -ExecutionPolicy Bypass -File scripts\setup_first_run.ps1
powershell -ExecutionPolicy Bypass -File scripts\check_environment.ps1 -RequireInstalled
powershell -ExecutionPolicy Bypass -File scripts\open_sellersprite_login_browser.ps1 -Site US
```

已有Python但不在PATH时向检查/准备脚本传 `-Python "本机python.exe绝对路径"`；图表依赖可传 `-NodeModules "已有node_modules目录"`。脚本先检查依赖可导入性，可用即复用，不执行安装；缺项才在本项目 `.venv`、`chart-runtime/node_modules` 及 `.workflow-state` 下载缓存内补齐，不向外部解释器或全局Node安装。已有同机项目浏览器配置时向启动器传 `-ProfileDir "本机已有目录"`，不要拷贝其它人的配置。浏览器启动器提供US/DE/UK/CA/FR；本地集合链接另外支持12站，两者不等同。

安装脚本先交付模板，再准备项目依赖；可传 `-TemplateDir` 指定模板目录。不自动安装系统Python、Node、Chrome或替用户登录，不会自动删除或重建已有环境。若缺软件，由AI明确指出缺项并完成适当的本机安装后继续。浏览器优先复用Chrome；自定义安装位置可设 `CHROME_EXECUTABLE`，离线图表同样复用它，不额外下载Chromium。

## 浏览器端口自动选择

每批开始先调用 `open_sellersprite_login_browser.ps1`。启动器先复用同一配置已运行的浏览器；需要新启动时优先9223，也可用 `-Port` 指定首选端口。首选端口被其它程序或其它配置的浏览器占用时自动跳过，尝试9223–9243范围，全部占用则由系统分配空闲端口。不会关闭占用程序，也不会为换端口另建一份丢失插件的配置。

启动器验证端口归属和DevTools响应后，才把 `port`、`cdp_url`、`debugger_address`、`profile_dir` 保存到 `.workflow-state/sellersprite/browser-config.json`。原配置其它字段保留。Python和Node网页入口默认读取本项目记录；AI临时编排Playwright时也必须读取其中的 `cdp_url`，不能写死9223。明确传入的CLI连接参数仍按调用值使用。

```powershell
$browser = Get-Content -LiteralPath '.workflow-state/sellersprite/browser-config.json' -Raw -Encoding UTF8 | ConvertFrom-Json
$browser.cdp_url
```

同一配置已运行但没有可用调试连接时，保留窗口并报告具体问题，不关闭其它浏览器或盲目换新配置。端口检测与浏览器启动之间若发生竞争而连接失败，不能把另一程序的响应记成成功。

## 站点和邮编自动选择

用户明确指定站点优先；否则按商品源链接、竞品链接依次识别，均无信息才默认US。已有默认邮编直接读取 `modules/shared/marketplaces.py`：US 10001、DE 10115、UK B100AB、CA M4Y1M7、FR 75000；用户指定邮编则覆盖。检查和设置浏览器实际配送地址由脚本执行，不让用户重复确认已知值。未配置完整业务的站点不虚构默认邮编或承诺支持。

输入读取只做必要结构定位，正常空值与页名前缀/首尾空白不暂停、不请求授权改名。用户已提供文件并要求分析时，准备后自动继续各阶段。

## 关键词阶段

完整运行、单项范围及续跑统一从 `scripts/run_research.py` 进入，详见[统一调度](research_orchestration.md)。原独立命令继续可用；完成后用accept导入检查点，或将参数数组交给run的recipe执行。不要用无参数旧总调度替代当前入口。

```powershell
$runtime = Get-Content -LiteralPath '.workflow-state/runtime.json' -Raw -Encoding UTF8 | ConvertFrom-Json
$env:CODEX_NODE_MODULES=$runtime.node_modules
$env:PYTHONPATH='.;modules'
$env:PYTHONUTF8='1'
& $runtime.python scripts\run_workflow.py `
  --source '用户本批Excel绝对路径' `
  --site US --amazon-postal-code 10001 `
  --steps keyword_research `
  --keyword-ppc-bid-mode latest-week `
  --keyword-trends-use-existing-browser
```

其余当前阶段使用 `new_workflow_trial.md` 的独立入口。不要去掉 `--steps keyword_research` 或往该命令加入市场、类目、评论步骤。复用手动关键词导出时先核对文件、关键词和站点，再使用该脚本对应导入参数。

## 监控与恢复

- 脚本终止当前子任务后，当前Codex仍须按[AI自主恢复](ai_recovery.md)检查实际日志、页面及文件并继续处理；超时、返回1或没有内置重试不是结束对话的理由。恢复命令、工具切换、定点补采及授权范围内代码修复由Codex据实决定，不能直接要求用户处理普通界面故障。waiting_ai和返回2由当前Codex接续执行；确实解决不了或需要本人操作才反馈。
- 启动前记录批次、范围、数量、源文件指纹和已有检查点；各阶段记录开始/结束、耗时、结果与失败项。没有实测依据不编造预计耗时。
- 约30秒报告真实进展；下载状态持续变化可继续等模块超时，单纯心跳不等于进度。连续60秒无日志、文件或页面变化，检查具体卡点；再次60秒无进展则停止当前子任务，保留成果。
- CDP单次连接20秒，先查本机 `/json/version`，只允许恢复同一项目配置重连一次，不结束其它Chrome或Python进程。
- 普通失败先自动诊断并最多定点补跑一次，不在首次异常后要求人工。关键词按[恢复规则](keyword_recovery.md)刷新原页重查一次，仍失败记录并继续下一词，连续3词失败才暂停；成功词清零，逐词保存，已记录普通缺项不挡住后续阶段，最终完整验收保持。类目按其独立规则不自动反复刷新。插件掉线先按[自动登录](sellersprite_plugin_login.md)在原页使用已填凭据恢复；验证码、密码错误、未填充、恢复超时或其它账号权限失败才交用户处理，不把失败转换为成功的空数据。
- 评论预取默认同时最多2个商品开页及导出，完成后补下一个，首批等待期间继续本地指标和截图。遇到验证时停止新访问，保留验证页；未完成导出停滞也停止补开，先核验文件再恢复。沿用同一浏览器配置，一轮运行中保持稳定网络线路。
- 关键词搜索在邮编已正确且仍处于同一搜索页时直接读取；改变邮编或离开搜索页后最多额外返回一次。验证页不能被登录探测导航覆盖，关键词/类目遇到未解决的登录、验证码或权限限制后不继续请求下一项；普通关键词抽屉失败按恢复规则继续，已有成功结果保留到检查点。
- 下载100%不等于文件保存；只在文件完成并校验归属后关闭商品页。失败页保留，续跑只传失败ASIN和必要参数。
- 正式模块和AI临时补采均按[标签管理](browser_tab_management.md)登记本次新建页，取证完成且成果保存后及时关闭。关键词导出与市场报告页同样收尾；用户原有页和未知历史页不按域名批量清理。断开CDP不能替代标签收尾。
- 基于检查点恢复；新源文件指纹或商品集合变化后重新准备对应分析，不能套旧JSON。不重复截图、下载或修改已成功部分。
- `connect_over_cdp`连接结束仅断开客户端/退出Playwright上下文，不调用 `browser.close()`。本机自己 `launch` 的离线图表浏览器可正常关闭。

关键词总入口监控文件可用 `scripts/inspect_workflow_monitor.py` 和 `scripts/monitor_workflow.py` 检查；预取有自己的 `manifest.json`、`events.jsonl`。主智能体串联的其它阶段也在本批目录记录结果、异常和输出路径。
