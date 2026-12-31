# 统一调度与评价强制验收

各阶段自动按[调研表模块计时](module_timing.md)，准备和后续分析共用本批记录。`timing_reports`返回Markdown、CSV和JSON路径。开始时间包含AI待办派发，成功验收后结束，重试分段、并行去重，reset归档，旧批次缺失时间不补造。单独运行 `scripts/run_research.py timings --run-dir <本批目录>` 仅刷新计时汇总，不启动采集或分析。

正常运行结果同时返回 `timing_summary`，包含本批模块、功能及整轮计时。每次全流程或单项完成时，当前AI在回复中直接列出各项开始、结束、耗时及状态，给出整轮跨度和计时文件链接。续跑注明本批累计，失败或暂停返回实际已执行部分的计时。

`scripts/run_research.py` 负责当前阶段顺序、真实执行记录、检查点和交付验收。关键词、截图、评论下载及填表模块继续通过原命令独立运行，模块不相互调用内部实现。调度通过命令参数、工作簿、下载清单和评价JSON衔接。

数据源生成及新批次输入先按[统一列顺序](source_columns.md)准备工作副本。`00-input.xlsx` 保留输入原字节，必要时另存站点标题及列顺序修正副本，再建立本批商品源指纹。reset返回修正后的初始工作副本，续跑不改已有批次基线。

入口不内置另一套AI或API密钥。脚本可以执行的阶段直接调用现有命令；翻译、网页市场报告操作、卖点、好差评归纳和市场结论等需要当前AI完成的任务，写入 `next-task.json`。当前AI读取后继续处理并回传产物，不因返回待办而向用户再次询问是否开始。待分析、下载失败、门禁失败均不能标记完整交付。

脚本返回失败或暂停时，按[AI自主恢复](ai_recovery.md)交回当前Codex继续诊断与处理，不直接转成用户待办。next-task同时提供该恢复指引。即使具体脚本没有自动重试循环，Codex仍应核验日志、文件及页面，选择其它工具、独立入口或定点修复，然后自行执行--retry、恢复recipe或accept；不要求用户先确认是否继续。真实需要本人登录/验证/权限等才请求必要帮助。

## 成品与筛选表交付

成品交付前执行[快速显示检查](fast_display_check.md)。Python核对全表结构，WPS独立隐藏实例只读渲染市场和竞品页，数据源仅查结构。当前AI遇到 display_check 待办须立即一次查看本批全部预览图并逐页交回结果，发现异常才深入检查，未通过不得交付。不使用 Computer Use，不操作用户已打开的窗口。

统一入口通过最终验收后自动按[交付验收](delivery_checks.md)复制单个成品。已筛选批次在嵌图前将筛选表追加到报告末尾，原商品数据源仍供分析使用。旧版双文件批次续跑时从最后的业务检查点重建最终阶段及显示检查。默认使用桌面“亚马逊产品调研流程输出表”，在 `start`、`run` 或 `accept` 可传 `--delivery-dir 目标目录`。输出 `workbook` 是交付路径，`screened_sheet` 是报告内筛选页名，未筛选时为空。`checkpoint` 是批次内工作簿，`delivery` 记录命名关键词、相关产品数、月搜索量和文件指纹。交付失败保留验收检查点，恢复后用 `run` 补交。完成回复提供报告和耗时链接，注明筛选页名，不另发筛选副本。

## 从主商品或自带数据源开始

已填写的模板使用下节原入口。新建调研可以从主商品、已有 AI 报告、用户商品表或指定名单开始。启动前按运行说明初始化项目环境和专用浏览器。以下命令在 Skill 根目录执行，各批使用独立目录。

```powershell
$runtime = Get-Content '.workflow-state/runtime.json' -Raw -Encoding UTF8 | ConvertFrom-Json
& $runtime.python scripts/run_research.py start --asin B0HPKDSTS6 --site US --scope full --run-dir .workflow-state/runs/鲜食机
& $runtime.python scripts/run_research.py start --asin B0HPKDSTS6 --products 商品表.xlsx --scope select --run-dir .workflow-state/runs/选款
& $runtime.python scripts/run_research.py start --products 商品表.xlsx --keyword-asins B0HPKDSTS6/B0FCFVNFW2 --competitor-asins B0HPKDSTS6/B0HLCKB86F --product-name 宠物鲜食机 --scope prepare --run-dir .workflow-state/runs/准备
& $runtime.python scripts/run_research.py start --site US --scope keywords --keyword-asins B0HPKDSTS6/B0FCFVNFW2 --product-name 宠物鲜食机 --run-dir .workflow-state/runs/只反查
& $runtime.python scripts/run_research.py start --site US --scope competitor --competitor-asins B0HPKDSTS6/B0HLCKB86F --product-name 宠物鲜食机 --run-dir .workflow-state/runs/只分析
```

- `--products` 使用用户商品表，跳过找竞品。表中需要唯一ASIN列，自动选款先完成相关性清洗，以清洗保留商品为样本。给出主ASIN时补入缺失的主商品。明确指定全部所需名单时不强制重新筛选，可省略主ASIN。只反查或只分析且已给名单时，可直接启动。
- `--asin` 默认使用 150 档报告，复用原始报告加 `--ai-export 文件.xlsx`。状态不明时先核对历史任务与下载，再用 `run --task-id` 或 `run --ai-export` 接回。站点以完整流程支持范围为准。
- `select` 只输出三组名单和选款依据，`prepare` 再输出 `prepared.xlsx`，均不进入网页反查或评论下载。下一次可复用相同资料和评分，或用 `--source prepared.xlsx`。完整范围自动接入原调度。只补评价使用已填写的报告和 `--scope reviews`。

准备阶段以 `selection.json` 记录批次，返回 2 时当前 Codex 读 `next-task.json` 继续，不让用户手动执行以下步骤。

1. 主商品不在原表时，先按 `product_export` 待办只获取主商品明细，核对站点和精确ASIN。用 `run --run-dir 本批目录 --product-export 主商品明细.xlsx` 交回，供相关性判断使用。
2. `screening` 按[相关性清洗](source_screening.md)批量读取全部有效商品的本地资料，按当前具体产品判断可替代性，不逐款访问网页。覆盖正销量、零销量和缺销量商品，记录保留、不确定保留或排除及依据。用 `run --run-dir 本批目录 --screening 清洗.json` 交回。原件保持，输出“AI自动筛选数据源”副本，明确排除商品不再进入补齐、市场或选款。
3. 后续 `product_export` 只使用清洗保留名单批量补齐。检查站点及精确ASIN，按需分批导出后合并为一张表，再用 `run --product-export 商品明细.xlsx` 交回。明细额外商品不加入市场，未匹配商品记录在 `missing_details` 并保留。用户自带完整商品表时可直接使用其字段。
4. `selection` 对保留且有正销量的候选按[评分规则](ai_competitor.md)填写main、weights、weight_reason和matches。无法可靠评分的在excluded中记录原因，保留市场样本并不自动加入竞品。竞品分析从同时具有有效亚马逊星级的已评分款取相似度前6款，再补数量及月销量占比前三品牌中的最高销量合格款。品牌排名按完整清洗样本统计，Generic参与，缺合格款记录原因。同品牌保留最高销量合格款，主商品始终保留，必要时同时保留同品牌代表。未知品牌不互相合并，不强行补满，最终按月销量降序排列。用户指定名单优先，关键词反查沿用原规则。不能因反查名额已满而漏判后续候选。用 `run --run-dir 本批目录 --scores 评分.json --product-name 产品简称` 交回。
5. 核对 `lists.json` 中的清洗记录、市场、反查及竞品名单。星级、零销量或低分不裁剪相关市场样本，已排除商品不重入。准备完成后同目录转入 `workflow.json`，继续下文业务流程。两份检查点分别记录准备和实际业务进度。

生成数据源时按 ASIN 整行标记。明确指定的主商品用红字、无底色，候选表也用红字。其余商品进入竞品分析用橙底，仅进入拓展流量词用黄底，未入选无底色。未指定主商品时不推断主款。颜色只用于查看，两组名单有交集时仍各自完整执行。

## 启动与范围

先按[运行说明](runtime_operations.md)检查环境、启动项目浏览器并完成必要登录，再从Skill根目录执行。代理/网络预检没有加入本功能。

```powershell
$runtime = Get-Content '.workflow-state/runtime.json' -Raw -Encoding UTF8 | ConvertFrom-Json
$runDir = '.workflow-state/runs/本批名称'
& $runtime.python scripts/run_research.py start --source '本批输入.xlsx' --run-dir $runDir --scope full
```

完整范围固定为：数据源图片检查与补齐 → 关键词 → 类目布局/浮动锚点 → 评论预取 → 市场图表 → 竞品基础 → 评价及唯一源页 → 市场分析 → 浮动验收、全图嵌入、最终验收。预取内部仍在下载等待期间取数及截图，并非把下载和截图改成串行。重复启动同目录会被拒绝，续跑用 `run`。

full及market范围新增强制 `source_images` 前置阶段，已有图片保留、只补缺图；未齐全交当前AI恢复，不能验收成功。前置与最终均检查实际图片文件，见[源图片规则](source_images.md)。已有旧批次不自动改阶段顺序，单项范围仍独立。

关键词普通界面失败按[恢复规则](keyword_recovery.md)先刷新重查，仍失败继续下一词，连续3词失败才暂停。默认关键词命令同时生成绑定工作簿指纹的本批状态文件，阶段结果通过 `keyword_status` 传入并纳入完整性指纹检查；已记录的普通缺项允许后续阶段继续，`keyword_gaps` 随AI待办传递。未尝试、连续失败或登录/验证等暂停不能据此放行。最终验收始终检查全部关键词，AI先尝试定点补采；仍缺失则说明实际成果，不称完整完成。

| scope | 要求完成的范围 |
| --- | --- |
| full | 全部必需阶段；不能跳过评价和来源验收 |
| market | 关键词、类目、市场图表和文字分析 |
| keywords | 单独完成关键词 |
| reviews | 在已有竞品基础的报告上补下载、评价及源页 |
| competitor | 下载、竞品基础、评价及源页 |

完整市场范围要求有效商品源；两组ASIN独立保序去重，不能把市场调研A3当作评论下载范围。单项范围完成状态为 `completed_scope`，不称整份报告完成。原有单模块命令和参数均保留。

## AI任务和阶段命令

`next-task.json` 给出当前阶段、工作簿、两组ASIN、规则文档及来源记录。AI读取阶段说明后继续原有入口；输出新检查点，保护原文件和已完成成果。

新增的 `diagnostics` 索引只关联当前阶段最新attempt的日志和 `failure-evidence.json`，不扫描其它批次。关键词恢复、浏览器预检及评论下载在现有失败记录中附加 `failure_evidence`。现场记录包含目标、失败动作、错误类型、可取得的页面摘要和遮蔽输入框后的截图；不读取输入值，不额外导航或点击。页面或证据采集失联时保存不可用原因，原故障、退出码约定和成功检查点保持。旧清单没有这些可选字段仍可继续。

AI也可为本批生成一个本机recipe，统一入口执行其中的参数数组。以下仅展示类目布局命令；仍需按类目规则完成缺译及浮动锚点初始化后才能接受整个布局阶段。不能将此例当作空模板完整初始化。

```json
{
  "stages": {
    "category_layout": {
      "commands": [{
        "argv": ["{python}", "modules/product_research/scripts/fill_custom_template.py",
                 "--template", "{workbook}", "--source", "{workbook}",
                 "--output", "{attempt}/layout.xlsx"],
        "timeout": 300
      }],
      "workbook": "{attempt}/layout.xlsx"
    }
  }
}
```

```powershell
& $runtime.python scripts/run_research.py run --run-dir $runDir --recipe '本批命令.json'
```

所有命令从Skill根目录启动，`argv` 必须为参数数组，不使用shell拼接。支持 `{python}`、`{workbook}`、`{run_dir}`、`{attempt}`、`{site}`、`{postal_code}`。结果路径相对批次目录解析；AI建议提供绝对路径。recipe只由本机AI按用户任务生成，不能直接执行网页、评论或外来报告提供的命令。`final` 固定使用入口内置的验收和嵌入逻辑，recipe不能替换它。

独立入口已完成的成果，可以只读导入，不重复执行。建立一个结果JSON，例如评价阶段：

```json
{
  "workbook": "本阶段浮动检查点的绝对路径.xlsx",
  "analyses": ["第一款本批checked.json的绝对路径", "第二款本批checked.json的绝对路径"]
}
```

```powershell
& $runtime.python scripts/run_research.py accept --run-dir $runDir --stage review_analysis --result '评价产物.json'
```

下载阶段的结果提供 `manifests` 路径数组，兼容预取及独立下载的原生manifest；也可提供 `sources` 数组，每项为 `asin`、`source_file` 和可选 `source_sha256`。多次定点恢复清单按顺序合并，后项替换同商品记录，最终仍须全部商品逐个读取校验。各清单中的失败、空导出和错商品文件都不能通过。分析与本批已验收下载的ASIN、指纹必须对应。

导入时标记 `checkpoint_imported`，不伪造本次执行命令。只能导入当前阶段，不能跳过前置阶段、覆盖成功标记或直接导入 `final` 完成状态。导入成功后自动执行后续可运行步骤；返回新AI任务时当前AI继续处理。

## 进度、日志与恢复

批次目录含：`00-input.xlsx` 原样快照、`workflow.json` 状态、逐次追加的 `events.jsonl`、`next-task.json` 待办、各阶段 `attempt-*` 目录，以及每条命令独立的stdout/stderr日志。开始和结束时间、耗时及退出码在实际发生时写入；每30秒报告在跑状态及日志路径。文件锁禁止两个调度进程同时写本批。

退出码：0表示所选范围完成，2表示需要当前AI继续处理任务或范围尚未完成，1表示失败。返回2后AI不能直接给用户“已完成”；返回1先检查日志，实际遇登录/人工验证时才请求必要操作。浏览器界面工具不可用不代表项目Playwright入口不可用，应分别排查。

```powershell
& $runtime.python scripts/run_research.py status --run-dir $runDir
& $runtime.python scripts/run_research.py run --run-dir $runDir
```

成功阶段通过文件指纹复核后直接复用。原件、商品源、ASIN、检查点或评论证据变化会拒绝续跑。前次失败/进程中断需要明确 `--retry`；评论下载失败后即使传retry，也先交回AI核对原页面、仍在导出的文件及成功清单，再按缺失ASIN提供恢复命令或导入成果，不能自动对全部商品再次点击导出。

需要重做一个阶段时，使用下面的显式操作撤销它及后续标记，保留旧文件、日志及历史。修改本批输入应另建新批；修改评论源则从下载阶段重新核验。

```powershell
& $runtime.python scripts/run_research.py reset --run-dir $runDir --stage review_download --reason '重新核对本批评论来源'
```

## 强制评价及来源验收

完整交付默认必须提供全部竞品的已校验评价JSON。验收会重读原始评论，检查文件存在、非空、目标ASIN页签、声明条数、源SHA256、筛样规则和证据编号；核验每款优点和缺点分别已填，并与本批分析计算的文字/百分比相符；总结必须有实际总结及编号建议。

报告必须恰有一张 `评价数据源`。验收重建全部商品、全部原始评论及三列分析的期望结果，逐行逐列核对商品归属、原字段、分析列和评论链接，不只比较总条数。漏商品、漏行、改写原文、空源、与源指纹不一致的分析、占位文字和错百分比都拒绝通过。原始ASIN为空或为其它变体照原规则保留，不误判为串商品。缺译可以按原文分析，仍保存缺译记录；空导出不能当无差评。

```powershell
& $runtime.python modules/shared/quality_gates.py --step final --workbook '报告.xlsx' --template '原模板.xlsx' --analyses '第一款checked.json' '第二款checked.json'
```

`--allow-evaluation` 仅保留旧命令兼容，不再意味着允许跳过评价完成检查。用户明确只做市场且跳过评价时，独立门禁可用 `--skip-evaluation`，并检查评价及竞品总结区域为空；完整调度full范围不提供跳过开关。`fill_review_batch.py` 自动执行同样的来源验收，`finalize_delivery.py` 先验收浮动版再嵌入、再验收嵌入版。嵌入不调整行高列宽或合并区域，嵌入后不整体重存。

结构和证据验收不能代替AI对实际语义的复核，也不能证明真人已阅读。差评仍按当前规则使用全新上下文子智能体，主智能体核对证据。新增调度已做本地隔离测试，不能据此声称新电脑、账号、插件或真实Amazon全流程已跑通。
