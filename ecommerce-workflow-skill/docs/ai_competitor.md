# AI 找竞品原始表导出

选品自动化的前置阶段。用户提供一个主 ASIN 和目标站点，使用卖家精灵「AI 找竞品」生成相关竞品列表并下载官方 Excel。当前阶段交付原始导出表，竞品筛选规则由后续开发决定。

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
