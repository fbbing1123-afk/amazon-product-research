# AI 找竞品及拓展流量词 ASIN 选取

用户提供一个主 ASIN 和目标站点，使用卖家精灵「AI 找竞品」生成相关竞品列表并下载官方 Excel。原始导出、补入主商品、拓展流量词选取三个步骤可以独立运行。

## 执行入口

从 Skill 根目录运行，使用 `.workflow-state/runtime.json` 记录的 Python 和本项目专用浏览器。

```powershell
$runtime = Get-Content -LiteralPath '.workflow-state/runtime.json' -Raw | ConvertFrom-Json
& $runtime.python scripts/run_ai_competitor.py --asin B0HC74BBHL
```

默认美国站、50 个相关竞品、开启变体去重。可用站点为 `US JP UK DE FR IT ES CA IN MX`，数量可选 `20 30 50 75 100 150`。生成一次报告会使用卖家精灵额度。

```powershell
& $runtime.python scripts/run_ai_competitor.py --asin B0HC74BBHL --site US --competitor-count 50 --output-dir .\outputs\ai-competitor
```

仅准备与核对表单可使用 `--prepare-only`，该模式不提交报告。正常运行会核对站点、ASIN、数量、变体去重，再提交一次，记录任务 ID 并等待报告完成。

## 续跑与交付

如果报告已提交，使用日志中的任务 ID 续跑，核对报告 ASIN 后等待完成并导出。生成状态不明确时，应先检查卖家精灵任务历史以找回任务 ID。

```powershell
& $runtime.python scripts/run_ai_competitor.py --asin B0HC74BBHL --site US --task-id <任务ID>
```

默认保存到 `outputs/ai-competitor/AI-Competitor-站点-ASIN-日期.xlsx`，重复文件名自动增加序号。Excel 必须完整可读，有 `Competitor Analysis` 工作表、ASIN 列和有效商品数据。保留卖家精灵原始文件和图片，按实际行数报告结果。导出通过校验后关闭本次任务页，失败或未完成时保留现场。

本入口复用词库工作流项目 `amazon-keyword-library-workflow` 的 AI 找竞品实现（`eb33d9e`），浏览器连接、文件验证、任务页管理适配本项目。原始竞品导出属于待筛选数据，不作为现有完整商品数据源直接启动调研。

## 补入主商品

AI 竞品原始表可能不包含查询所用主 ASIN。先核对 `ASIN` 列，缺少时使用现有 `build_collection_url([asin], site)` 生成单商品集合链接并获取卖家精灵商品导出。在专用浏览器插件不可用时，可在卖家精灵网页「查竞品」按该 ASIN 查询，核对结果并导出。网页导出提交后在「我的导出」找到对应新任务，确认完成和文件实际包含目标 ASIN 后下载。

```powershell
& $runtime.python scripts/append_main_product.py --ai-export 原始竞品.xlsx --product-export 主商品导出.xlsx --asin B0HC74BBHL --output 补入主商品.xlsx
```

按精确 ASIN 匹配唯一商品行，在原始竞品表末尾追加一行并附主图，主商品整行字体标红。生成独立 Excel，保留既有竞品内容、图片及样式。当前网页查竞品的查询和导出由 AI 操作，追加由脚本执行。

主商品字段来源如下：ASIN、品牌、品牌链接、父 ASIN、月销量、评分数、评分、上架时间直接取同名导出字段；价格取导出的价格及币种，按原竞品表格式显示；图片取商品主图链接；核心产品名取商品标题；关键特征概括拼接导出的亮点和详细参数原文。标签列留空，以整行红色字体识别主商品。商品属性不作 AI 推测或补写。

## 拓展流量词 ASIN 选取

仅在要求自动选取反查 ASIN 时执行。用户已指定反查名单时直接按其名单操作。先确认 `Competitor Analysis` 中有唯一的主 ASIN，使用该 ASIN 识别主商品，不依赖字体、标签或行号。缺少主商品时先按上节补入。

```powershell
& $runtime.python scripts/select_keyword_asins.py --ai-export 补入主商品.xlsx --asin B0HC74BBHL
```

首次调用输出候选行。当前 Codex 对照主商品的核心产品名、关键特征概括及必要时的图片，逐行判断产品类型、主要用途、购买意图能否替代主商品。排除单独配件、耗材和用途不同的商品，主商品本身是配件或耗材时按同类用途判断。标签只辅助判断。证据不足的先核实，仍无法判断的排除并说明。将全部同类竞品的实际 ASIN 作为 PowerShell 数组 `$related` 传入，脚本自行排名。无需用户手动挑选。

```powershell
& $runtime.python scripts/select_keyword_asins.py --ai-export 补入主商品.xlsx --asin B0HC74BBHL --related $related --template 本批调研.xlsx --output 调研反查副本.xlsx
```

- 默认主商品排首位，另取最多 5 款竞品。`--exclude-main` 只查竞品，`--count` 调整竞品名额。两种模式均排除主商品的其它变体。
- 仅按同类竞品的正整数月销量降序取样，同销量按表中先后。相同 ASIN 或父 ASIN 只取排名最前者，父体空缺按自身 ASIN 去重。销量缺失或为零不参与竞品排名。不足时按实际数量返回并说明缺口，没有合适竞品时不写入副本。
- 返回 `keyword_asins`、缺口 `shortfall` 和逐行依据 `decisions`。省略模板和输出参数只预览名单。写入时仅替换当前模板副本中市场调研 A3 的反查名单，写后核对关键词程序读取结果。原件、竞品分析 A1 和商品数据源保持原样。
- 仅选取时交付名单和依据。需要继续反查时，将副本交给[关键词阶段](new_workflow_trial.md)，按本批站点运行，使用新批次目录。
