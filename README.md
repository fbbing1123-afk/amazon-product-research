# 亚马逊选品调研自动化｜当前测试版

新增[调研模块计时](ecommerce-workflow-skill/docs/module_timing.md)，按关键词搜索量及趋势、类目节点、市场数据分析、竞品分析汇总开始、结束和耗时，另列准备及各功能明细。每批自动提供“模块耗时.md”和可用Excel打开的“模块耗时.csv”，保留断点续跑和重试记录，报告原样保留。

当前流程提供[从主商品、自带数据源或指定名单启动](ecommerce-workflow-skill/docs/research_orchestration.md#从主商品或自带数据源开始)。可只选款、只准备模板或继续完整调研。自动模式先进行[相关性清洗](ecommerce-workflow-skill/docs/source_screening.md)，保留原导出，生成“AI自动筛选数据源”副本。补齐、市场统计、普通选款和品牌补款共同使用保留名单，不确定的商品保留。自动竞品须有正月销量和有效亚马逊星级，从合格已评分候选中取相似度前6款，再补数量占比前三和月销量占比前三品牌的最高销量合格代表款。品牌排名按完整清洗样本统计，Generic正常参与，无合格代表款记录原因。同品牌保留最高销量合格款，主商品始终保留，需要时与同品牌代表款同时保留，最终按月销量降序排列，品牌行标注排名。用户明确指定的名单优先，已填模板和原有单项命令继续可用。

用户提供本地评论时，使用[父体评论导入与安全重跑入口](ecommerce-workflow-skill/docs/sellersprite_review_analysis.md#用户提供父体评论与已有成品重跑)。先核对商品源中的父子ASIN关系，再按本批原文分析。缺少对应评论源明确标为“未提供评论源（未分析）”，局部结果不能充当完整调研验收。

当前流程支持[卖家精灵 AI 找竞品及拓展流量词选取](ecommerce-workflow-skill/docs/ai_competitor.md)。Codex 根据主商品的品类和买家需求，为本批统一分配外观、功能、材质、用途和价格的权重。脚本先按月销量降序选取加权匹配度达到 80%（8 分）的款，不足 9 款时再按得分降序补选，同分优先月销量高的款。最终名单与主 ASIN 一起写入模板副本的市场调研 A3。

2026-12-09新增竞品“品牌”行适配，兼容旧模板，并修复增补规格换行验收及类目截图重绘后的宽度恢复。已完成本机智能眼镜整轮调研：93条商品源、4关键词、3类目、7竞品、48条原评论、117图嵌入；未执行WPS界面显示验收。模板按用户要求替换为“副本-开发-有数版.xlsx”原文件，含品牌行、93条示例商品及图片；新产品使用时替换示例ASIN、商品源及对应图片，已有填写副本不覆盖。

2026-12-04按用户要求，将`fix/colleague-run-recovery`截至`c31c358`的全部8次提交快进合入`main`，作为当前使用版本。包括关键词精确归属与下载入口、类目链接清理、插件网页账号同步、可信网页原评论恢复，以及最新评价规则：插件正常但无评论下载入口时按约定标“无评论”继续；缺译直接按原文分析；默认合并本文件中原始ASIN非空的变体，仅用户明确指定时再精确筛选。原始ASIN为空的评论保留源行但不分析，既有VP/Vine、星级及赞同数规则保持。已有克隆保存自身改动后切换main并执行`git pull --ff-only origin main`；新下载直接使用main。

本机第二轮完整业务调度约34分11秒，发生一处类目图边界失败并定点补采成功；JAKEMY首次无下载入口、补读规格时入口恢复，原因尚未确认，无入口跳过可能减少评论覆盖。本轮32条评论、86图嵌入，WPS原生显示未验证。该实跑发生在最后一次ASIN空白选样调整之前；最后的新选样规则100项相关回归通过，尚未按新规则重跑完整网站流程。首次本机实测细节见[实测记录](ecommerce-workflow-skill/docs/business_trial_20261204.md)，历史记录保留当时规则及验证范围。

2026-12-03 已按 [R01—R06 改进清单](ecommerce-workflow-skill/docs/review_checklist.md)完成修订，保留 Codex + Playwright 架构。**现已完成一次本机美国站完整业务实测：测试中修复依赖探测中断及空白源指纹误判，再复用成功成果续跑通过。** 8关键词、6类目、5竞品及33条评论完成，88张图片嵌入并经WPS只读检查；详见[真实业务测试记录](ecommerce-workflow-skill/docs/business_trial_20261203.md)。此前182项回归中177项通过、5项条件跳过；本轮调度18项通过。单次实跑未覆盖全部异常分支或新电脑，不代表R01—R06所有故障场景均经真实网站验证。按用户要求，已将测试分支截至`74039c7`的全部10次提交及合并记录纳入`main`，并于2026-12-03推送GitHub主线；同事更新main即可取得实测修复，原测试分支不再作为推荐拉取入口。新增依赖psutil缺失时只在项目内补齐；旧固定测试包不会自动更新。

当前源码新增统一调度、断点续跑和评价/评论来源强制验收，包含类目前10及市场分析自动填写。桌面已分发的20261127-test1包保持原快照，不会自动更新；本次未重新打包。统一按当前流程执行。先阅读 [开始使用.txt](开始使用.txt) 和 [使用指南](ecommerce-workflow-skill/docs/使用指南.md)。

所有 Amazon、卖家精灵、评论下载、关键词反查、类目截图和详情页补采，必须使用[项目专用浏览器](ecommerce-workflow-skill/docs/project_browser.md)。禁止使用普通 Chrome/Edge、Computer Use 新建的普通标签页或猜测端口替代；启动前必须核验 `profile_dir`、`browser_path`、实际 `port`、CDP 地址及端口进程的 `--user-data-dir` 归属。核验失败时先运行项目内 `ecommerce-workflow-skill/scripts/open_sellersprite_login_browser.ps1` 复用或启动正确配置，未核验通过不得继续业务操作。

卖家精灵插件掉线时，评论下载、竞品取数及类目截图会尝试使用浏览器已保存并自动填好的账号密码重新登录，恢复后继续原阶段。验证码、密码错误或恢复超时会保留进度并提示处理，详见[插件自动登录](ecommerce-workflow-skill/docs/sellersprite_plugin_login.md)。

任务页面按[标签管理](ecommerce-workflow-skill/docs/browser_tab_management.md)收尾：本次新建的关键词、商品、截图及报告页在成果保存校验后及时关闭，AI临时补采也遵守；用户原有页和未完成任务页保留。

关键词趋势抽屉打不开时按[恢复规则](ecommerce-workflow-skill/docs/keyword_recovery.md)刷新页面并重新查询一次；仍失败自动记录、继续下一词，默认连续3词失败才暂停。已成功结果逐词保留，普通缺项允许后续阶段继续，最终完整验收仍会列出未补齐项。该功能及Codex自主诊断恢复指引已于2026-12-01合入main并同步GitHub；已克隆项目可更新main，旧固定测试ZIP不会自动更新。

## 准备与填写

- 从本仓库克隆，或通过GitHub的“Code → Download ZIP”完整下载解压。在能读写本地文件和执行命令的AI工具中打开本目录，让AI读取 [SKILL.md](ecommerce-workflow-skill/SKILL.md)。
- 首次未提供工作簿时，AI会先把填写模板原样复制到桌面 `亚马逊产品调研模板/产品调研-待填写.xlsx`，并给出可点击的文件链接。也可双击根目录 [领取填写模板.cmd](领取填写模板.cmd)，无需先安装Python或Node。重复领取保留已有填写内容。
- 先检查已有环境；可用的Python和Node依赖直接复用，缺项才安装在项目目录。推荐Windows、Python 3.12、Node.js 22/24、Chrome。
- 项目浏览器自动选择空闲端口并保存，各阶段直接读取实际地址。在该浏览器安装卖家精灵插件，分别登录插件、卖家精灵网页和Amazon；脚本使用Playwright连接。
- 在领取的副本中，按 [模板填写说明](ecommerce-workflow-skill/docs/模板填写说明.md) 填市场调研A3的关键词反查ASIN、竞品分析A1的对比ASIN，并填入自己的商品数据源。[模板母版](ecommerce-workflow-skill/assets/产品调研模板.xlsx)随仓库提供，无需向作者另行索取；已有填好的工作簿可直接继续使用。

## 当前流程

完整及市场流程首先[检查并补齐数据源图片](ecommerce-workflow-skill/docs/source_images.md)，已有图不重复下载。缺图优先使用源表同ASIN图片和该行商品主图链接，必要时才访问商品页；保留原文件，补图不改变单元格大小。也可独立使用 `scripts/repair_source_images.py` 修复UK/US等站点导出表。

商品数据源工作副本采用[统一列顺序](ecommerce-workflow-skill/docs/source_columns.md)，月销量、月销售额、价格、上架时间依次紧跟ASIN。币种、图片、格式和其它字段保留，原导出单独保存，各模块继续按表头读取。

由当前Codex负责[异常诊断与自主恢复](ecommerce-workflow-skill/docs/ai_recovery.md)：脚本出错后继续查看日志、页面和文件，选择恢复方法、换工具或定点补跑；无需把每种临时异常都写入脚本，不因普通故障立即让用户处理。确实解决不了或需要本人操作时才反馈。

市场调研含关键词、数量占比前10个类目、12项指标和九张图；AI自动填写七处市场分析及总结，关键数字、判断和建议局部标红，见[分析规则](ecommerce-workflow-skill/docs/market_narrative.md)；本地生成集合链接，无200条截断。竞品默认最多2个同时开页及导出评论，等待期间截图填数，完成后补下一个；主图取网页高清原文件，类目图、主图及三张市场报告截图先原尺寸浮动定位。全部填数结束后[统一嵌入图片](ecommerce-workflow-skill/docs/final_image_embedding.md)，不调整行高、列宽或合并区域。评价基于本批VP/Vine评论，全部原评论合并回唯一评价数据源。

上传已填写的工作簿并要求分析后，AI会自动继续各阶段，不要求再次确认开始。站点按用户指定、商品源链接、竞品链接依次确定，无信息才默认美国；邮编自动读取已有配置。评分等空白及模块页名前缀差异不影响启动。

从[统一入口](ecommerce-workflow-skill/docs/research_orchestration.md) `scripts/run_research.py start` 建立本批并调度现有模块；需要AI的步骤生成待办，由当前AI继续完成。完整运行、单项范围及续跑均保留，原模块可独立调用。完整报告必须核验全部评价、原始评论及唯一源页，未完成阶段不能标记完整交付；交付要求见[验收规范](ecommerce-workflow-skill/docs/delivery_checks.md)。旧 `run_workflow.py` 仍只复用关键词阶段。

Amazon已知确认页按[接入说明](ecommerce-workflow-skill/docs/amazon_checkpoint.md)在业务内唤醒目标页、尝试勾选并继续。确认通过却跳到其它普通页面时自动重进原目标一次，随后核验目标、邮编及插件；仍失败则保留进度。已启动评论导出不重复触发。已使用用户Excel进行美国站真实试跑，实际确认恢复及剩余限制见接入说明；上述功能已纳入当前main主线；本轮业务验证范围保持不变。

## 测试与版本

固定20261127-test1包的改动、验证范围和同事测试步骤见[测试版说明](ecommerce-workflow-skill/docs/test_release_20261127.md)，本次新增功能见[统一调度说明](ecommerce-workflow-skill/docs/research_orchestration.md)及CHANGELOG，日常操作见使用指南。最终图片采用WPS单元格图片格式，请用WPS查看。[多站点配置](ecommerce-workflow-skill/docs/multi_marketplace.md)统一覆盖12站的链接、采集参数、邮编及报告币种，目标功能仍以站点页面和账号权限为准。当前完整真实业务主要验证美国站，其它站点尚未逐站完成整轮实跑。新电脑需核验本机账号、插件及实际采集。

新构建的同事测试包不带Git历史、账号状态、其它业务表、业务截图、评价缓存或依赖目录；包含用户明确指定的模板（当前带示例商品及图片）。历史固定ZIP保持原内容，不随仓库更新。包内 `PACKAGE-MANIFEST.json` 标明源提交及文件SHA256。

2026-11-30按用户授权，将db63f57的统一调度与评价/评论来源强制验收合入main并同步GitHub，当前主线包含上述功能及完整历史。桌面20261127-test1测试包仍固定对应7787304，本次未重打，不包含这些新增功能。GitHub的“Code → Download ZIP”是当前主线源码快照，不含测试包生成器附加的PACKAGE-MANIFEST.json；独立测试包以包内清单为准。维护者打包方式见 [分发说明](ecommerce-workflow-skill/docs/distribution.md)。
