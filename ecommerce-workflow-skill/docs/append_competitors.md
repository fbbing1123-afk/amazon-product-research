# 已有报告增补竞品

只补少量竞品时，使用 `modules/competitor_analysis/append_competitors.py`，不重跑市场、关键词、类目及原竞品，不为每次追加另写插列脚本。默认全部通过代码写表和校验，不调用computer-use、WPS/Excel界面、COM或截图。用户明确要求目视检查时再按指定范围操作。

网页采集及语义分析仍使用当前流程：项目浏览器和Playwright取得新增商品规格、主图及原评论，主智能体归纳好评，本批全新子智能体分析差评。入口只消费实际采集的证据，不编造数据、不用固定词库替代分析。

## 调用

从Skill根目录执行：

```powershell
python modules/competitor_analysis/append_competitors.py --workbook "原报告.xlsx" --content "本批增补内容.json" --analyses "新增商品一/checked.json" "新增商品二/checked.json" --output "补充完成.xlsx" --manifest "增补记录.json"
```

content JSON包含 `products` 数组、`summary_actions` 和 `summary_highlights`：

- 每项product包含 `asin`、`main_image` 和 `values`。main_image直接使用 `collect_product_images` 返回的完整资产，不使用示意占位或自行构造归属字段。
- values的键名匹配报告实际标签：`月销量`、`价格($)`、`上架时间`（YYYY-MM-DD）、`评分/评论数`、`产品卖点`，以及原表全部对比维度，例如`尺寸`、`材质`、`随附配件`。未知或冲突明确写出；数值仍为数值，真实0保留。
- 优缺点及其百分比由已校验分析生成，不能在values自行填入。只传新增商品的分析，不要求旧商品重新分析或改指纹。
- summary_actions沿用[总评增量入口](sellersprite_review_analysis.md#新增竞品后的总评增量修正)的 `replacements` 和 `append_improvements`；summary_highlights是需要局部标红的短语数组。

## 自动处理与边界

按实际详情链接定位末款，保序追加并复制列宽和样式，扩展标题/总结合并区，复制原评价的纵向合并。原行高和已有列宽不调整。重复且内容相同的输入只写一次，内容冲突或原表已有ASIN拒绝覆盖。

唯一评价数据源原行保持，只追加新增商品下载的全部评论及三列分析；按原表头对齐。总结仅精确替换和追加编号，规格数字局部红色加粗。主图原文件加入后自动嵌入全部剩余浮动图，不能用openpyxl整体保存原生图片报告。

发布前只做一次原有内容、评论和媒体前后对照，核对新增值、日期、评论来源、合并和行高。失败不发布成品、不覆盖原件。代码校验不冒称原生桌面显示验证。

本入口面向已有独立总评合并区及当前“评价数据源”的报告；新旧评论字段须一致（顺序可不同）。异构来源先做对应字段适配，不猜字段。采集异常继续按AI自主恢复规则处理。

## 验证范围

2026-12-08隔离验证覆盖完整追加、重复去重、零销量、日期、百分比、图片嵌入、原评论/原生部件保护、源变化和占用区域拒绝。实际压花器报告经入口从8款增至12款，追加27条原评论，总源80条。按用户要求未做新增内容的桌面显示验证。
