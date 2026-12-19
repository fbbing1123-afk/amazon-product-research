# AI 找竞品及拓展流量词 ASIN 选取

用户提供一个主 ASIN 和目标站点，使用卖家精灵「AI 找竞品」生成相关竞品列表并下载官方 Excel。原始导出、补入主商品、拓展流量词选取三个步骤可以独立运行。

## 执行入口

从 Skill 根目录运行，使用 `.workflow-state/runtime.json` 记录的 Python 和本项目专用浏览器。

```powershell
$runtime = Get-Content -LiteralPath '.workflow-state/runtime.json' -Raw | ConvertFrom-Json
& $runtime.python scripts/run_ai_competitor.py --asin B0HC74BBHL
```

默认美国站，选择「150个相关竞品」并开启变体去重。仅在用户指定其他数量时改档。可用站点为 `US JP UK DE FR IT ES CA IN MX`，数量可选 `20 30 50 75 100 150`。生成一次报告会使用卖家精灵额度。

```powershell
& $runtime.python scripts/run_ai_competitor.py --asin B0HC74BBHL --site US --competitor-count 150 --output-dir .\outputs\ai-competitor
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
& $runtime.python scripts/select_keyword_asins.py --ai-export 补入主商品.xlsx --asin B0HC74BBHL --review-dir 本批对照
```

脚本按月销量降序生成对照页，每页左上角为主商品，旁边按排名展示竞品、ASIN、月销量和价格。同名 JSON 保存原行号、商品名、价格和关键特征。卖家精灵导出已按父体去重，这里仅去除重复 ASIN。销量相同按原表行序，月销量为零或无有效数据的竞品跳过。

当前 Codex 按返回的 `pages` 顺序打开 PNG，对照同名 JSON。原表有材质、尺寸、件数等列时可查看 `specs`。月销量决定查看顺序。按脚本返回的 `review_priority` 逐款判断，不设固定分值，选满 9 款相似竞品即止。

1. **产品外观**。比较主体轮廓、结构、布局、底座和支撑方式。排除拍摄角度、背景和配色的干扰。结构明显不同的款，即使场景相同、销量高，也不为凑数入选。
2. **产品功能**。核实核心需求和实际兼容性。例如主商品用于夹持圆管，外观相似但明确不支持圆管的支架应排除。
3. **产品材质**。优先核对主体及主要受力部件的材质，考虑耐用性。不能凭颜色、光泽推断材质，未知也不代表材质不同。
4. **产品用途**。看实际使用中能否相互替代。同一种圆管夹分别宣传游艇栏杆和房车梯子，只要实际兼容，就不能仅因宣传场景不同排除。
5. **产品价格**。优先比较同币种、相近规格的售价。结合尺寸、材质、件数和随附配件解释价差，不按尺寸线性折算，也不单凭标价差排除。

关键证据不足或图文冲突时先执行[详情页补查](#详情页补查)。将符合要求的竞品 ASIN 作为 PowerShell 数组 `$related` 传入，由脚本自动添加主商品。说明入选依据及排除靠前热销款的主要原因。

```powershell
& $runtime.python scripts/select_keyword_asins.py --ai-export 补入主商品.xlsx --asin B0HC74BBHL --related $related --template 本批调研.xlsx --output 调研反查副本.xlsx
```

- 主 ASIN 固定排首位，占 1 个名额，另取 9 款相似竞品，合计最多 10 个。`--count` 可调低竞品数量。相似款不足时按实际数量返回并说明缺口，没有合适竞品时不写入副本。
- 返回 `keyword_asins`、缺口 `shortfall` 和逐行依据 `decisions`。省略模板和输出参数只预览名单。写入时仅替换当前模板副本中市场调研 A3 的反查名单，写后核对关键词程序读取结果。原件、竞品分析 A1 和商品数据源保持原样。
- 仅选取时交付名单和依据。需要继续反查时，将副本交给[关键词阶段](new_workflow_trial.md)，按本批站点运行，使用新批次目录。

### 详情页补查

由当前 Codex 判断是否需要更多证据并主动执行。主商品本身不清楚时先核实主商品。例如两款正面外观相同，但看不出背面固定方式、是否带底座或是否为配件包，应在决定是否入选前补查。清楚的款直接判断，无需逐个打开 150 个商品。

用本批主 ASIN、待核实的 ASIN 和 AI 找竞品报告的实际站点运行。主商品也可作为待核实对象。同一批同款已补查成功时复用证据。

```powershell
& $runtime.python scripts/select_keyword_asins.py --ai-export 补入主商品.xlsx --asin $mainAsin --site $site --review-dir 本批对照 --inspect-asin $targetAsin
```

1. 脚本只接受本批主商品或有效销量候选。使用项目浏览器新建任务页，按站点访问详情页。配置了邮编的站点执行配送邮编核验，其他站点沿用当前配送设置。采集前后均检查实际站点、链接和选中的 ASIN。
2. 打开返回的 `detail.json` 和相关 PNG，结合原商品图核对当前变体的结构、功能、主体材质、实际用途和价格。先确认产品尺寸、套装件数和配件再解释价差，区分产品尺寸与包装尺寸。只把核实后通过的款放入 `$related`，说明决定性的差异或相似点。不得将附图中的场景道具当成随附配件。
3. 详情未加载或跳转到其他变体时先恢复原商品再定点补查。若仍无法确定，说明缺了什么证据，跳过该候选并按销量继续。主商品关键特征仍不清楚时先解决主商品疑点，不用其它变体代替。补查成功后关闭本次新建页，失败或待验证时保留现场。单独补查不修改工作簿、不调用评论下载或关键词反查。
