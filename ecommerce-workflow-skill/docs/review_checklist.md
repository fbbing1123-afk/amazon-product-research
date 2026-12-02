# amazon-product-research 改进清单 v1

核对日期：2026-12-02（北京时间）
仓库：https://github.com/fbbing1123-afk/amazon-product-research
核对基线：`1808741c8a4015d383ac0883e5f2a63d55fa162e`
当前状态：已完成 R01 的实现与隔离验收；真实平台业务尚未重跑；仅本地修改，未推送。

**当前架构已经是“Playwright 执行 + 当前 Codex 判断与恢复”。本清单在这个架构上修正具体问题，不把已有的 Codex 接管、检查点或定点续跑当作待新增能力。**

## 固定范围与执行规则

后续按 R01 → R02 → R03 → R04 → R05 → R06 逐项排查、实现和验收，优先级用于说明影响程度。每项保留“复现证据、改动文件、验证结果、剩余限制”；涉及多个入口的项目逐个记录覆盖情况。

每项依次勾选：`[ ] 已复核`、`[ ] 已实现`、`[ ] 已验收`。没有通过相应验收，不标记完成。后续源码与基线不同时，先核对对应问题是否仍存在；已修复项说明证据后记为“基线后已解决”，不重复改写。不能复现的项目说明条件，不盲目修改。发现额外问题时，另列补充项及影响，不把额外业务重构混入本轮。

本轮继续使用现有 Python、Playwright、项目 Chrome、Codex 接管、`run/accept/--retry` 和最终数据验收。引入 Browser Use、Jev、额外模型 API、脱离 Codex 的无人值守执行器，都不属于这六项。

## 总表

| 编号 | 优先级 | 改进内容 | 核对依据 |
| --- | --- | --- | --- |
| R01 | 高 | 超时及中断后回收本次工作子进程，防止后台继续执行 | 临时父进程被调度器终止后，子进程仍在稍后写出文件 |
| R02 | 高 | 准确区分普通故障、页面提示和真正需要人工的验证 | 普通提示文字触发验证码暂停；临时超时被预检统一标成需人工 |
| R03 | 中 | 普通弹窗先处理和验证，再按既有规则决定刷新 | 有“关闭”按钮的弹窗被直接刷新，刷新后弹窗仍存在 |
| R04 | 中 | 调用时读取当前 CDP 端口，避免复用函数连到旧端口 | 配置改为 19291 后，已导入函数的默认端口仍为 9223 |
| R05 | 中 | 清理重复函数定义，保证修改落在有效实现上 | 发现四组同名重复定义，后面的定义覆盖前面的定义 |
| R06 | 中 | 为现有 Codex 接管补齐统一、最小的故障证据索引 | 已有日志、待办和部分截图，但故障任务未统一关联这些现场信息 |

## R01：超时及中断后的工作子进程回收

状态：`[x] 已复核` · `[x] 已实现` · `[x] 已验收`

**位置与事实。** `ecommerce-workflow-skill/modules/shared/research_workflow.py` 的 `Workflow.command()` 在异常路径只对直接子进程调用 `terminate()`，随后等待退出。隔离复现中，命令先派生一个工作子进程，父进程超时结束后，工作子进程仍写出了文件。工作流已经报告失败，后台操作却未停止，后续重试可能与遗留执行重叠。

源码：[research_workflow.py:364](https://github.com/fbbing1123-afk/amazon-product-research/blob/1808741c8a4015d383ac0883e5f2a63d55fa162e/ecommerce-workflow-skill/modules/shared/research_workflow.py#L364)。现有 `shared/subprocess_runner.py` 有进程树清理函数，但不能未经核对就套用到所有进程。

**实施范围。** 核对本次命令与派生工作进程的归属，完善超时、中断时的清理和失败记录。评估共用现有实现，避免新增第三套清理逻辑。清理范围必须保护项目浏览器、用户浏览器、仍需保留的下载现场和无关进程；不得按进程名批量结束 Python 或 Chrome。异常记录保留最初失败原因，清理失败作为附加诊断记录。

**验收条件。**

- 隔离命令派生一个延迟写文件的工作子进程；命令超时后，该工作子进程停止，延迟文件不再出现。
- 无关的对照进程继续运行；浏览器及保留下载现场不因清理被关闭或取消。
- 主进程正常退出、非零退出、超时、中断均有明确记录；清理失败不掩盖原异常。
- 原有调度、日志、检查点及重复执行保护测试继续通过。

**本次实现与验收（2026-12-02，仅本地）。** 统一超时与中断的工作进程清理并保留浏览器 验证：原调度17项及新增6项通过；真实工作子进程、无关对照进程、隔离Chrome保留、清理失败和中断均已验证；中断收尾修正后定点回归通过。提交标记：`R01 统一超时与中断的工作进程清理并保留浏览器`。未推送GitHub。

## R02：故障分类与人工处理标记

状态：`[ ] 已复核` · `[ ] 已实现` · `[ ] 已验收`

**位置与事实。**

- `keyword_trends/sellersprite_playwright_runner.py:evaluate_state()` 对整个页面文字进行验证码关键词匹配。隔离页面只有正常关键词输入框和“使用说明：遇到验证码时可以联系管理员”，没有验证码控件，仍返回 `manual/captcha`，随后 `guard_manual_state()` 抛出 `ManualActionRequired`。
- `competitor_analysis/preflight_browser.py:main()` 捕获全部异常并输出 `needs_user_action`。注入普通 `TimeoutError` 后，也得到该标记。

源码：[evaluate_state:131](https://github.com/fbbing1123-afk/amazon-product-research/blob/1808741c8a4015d383ac0883e5f2a63d55fa162e/ecommerce-workflow-skill/modules/keyword_trends/sellersprite_playwright_runner.py#L131)、[预检异常出口:141](https://github.com/fbbing1123-afk/amazon-product-research/blob/1808741c8a4015d383ac0883e5f2a63d55fa162e/ecommerce-workflow-skill/modules/competitor_analysis/preflight_browser.py#L141)。

**实施范围。** 页面分类应结合当前可见的验证容器、交互控件和明确的阻断提示，避免把帮助说明或普通文本当成验证现场。保留“明确阻断提示”识别，不把无独立输入框的验证页误当正常页。预检区分连接、加载、定位等普通故障，与实际需要本人输入、验证或权限的故障。允许增加结构化原因字段；先检查退出码和状态的现有调用方，保持兼容。普通故障继续交给现有 Codex 恢复路径。

**验收条件。**

- 正常说明文字提到“验证码”“安全验证”等内容时，不直接触发人工暂停。
- 真正的验证码控件、明确阻断验证页、权限不足及无法恢复的登录问题仍准确识别，并保留现场。
- 普通 CDP 连接失败、超时、控件定位失败保留原错误类别，不统一声称需要人工。
- 插件自动登录、Amazon 已知确认页恢复及“不重复提交”的原有测试继续通过。

## R03：普通弹窗的恢复选择与结果验证

状态：`[ ] 已复核` · `[ ] 已实现` · `[ ] 已验收`

**位置与事实。** `sellersprite_playwright_runner.py:safe_auto_handle_page_issue()` 将普通弹窗直接映射为 `page.reload()`。隔离测试提供有“关闭”按钮的通知弹窗，调用后发生一次刷新，弹窗仍然可见，但函数返回 `action=reload`，没有表达遮挡是否真正解除。

源码：[safe_auto_handle_page_issue:204](https://github.com/fbbing1123-afk/amazon-product-research/blob/1808741c8a4015d383ac0883e5f2a63d55fa162e/ecommerce-workflow-skill/modules/keyword_trends/sellersprite_playwright_runner.py#L204)。

**实施范围。** 在当前关键词页面恢复入口内，优先识别可明确关闭的普通通知，执行最小必要动作并重新检查遮挡和目标控件。无法确定弹窗含义时保留证据交给现有 Codex，不盲点“确定”。需要刷新时沿用现有有限重试规则，记录刷新前后的查询目标。保留关键词失败后刷新重查一次、逐词保存、连续三词失败暂停等既有业务规则。

**验收条件。**

- 可关闭通知能关闭并确认目标控件可操作，不因该通知而直接刷新。
- 刷新后仍存在的遮挡被记录为未恢复，不能仅因执行过刷新就报告恢复成功。
- 遇到登录、验证码、权限或业务确认弹窗时，不按普通通知自动点击。
- 未解决状态会保留现场和原因，刷新及重试不会无上限循环。
- 既有关键词刷新重查、失败计数、成功结果保留测试继续通过。

## R04：读取 CDP 端口的时机

状态：`[ ] 已复核` · `[ ] 已实现` · `[ ] 已验收`

**位置与事实。** 部分函数使用 `port=get_browser_port()` 或 `debugger_address=get_debugger_address()` 作为定义时默认值。Python 导入模块时已计算默认值；同一进程内启动器更新配置后，不传参数调用仍可能使用旧值。隔离复现中，当前配置读取结果为 19291，`run_sellersprite_workflow()` 的默认值仍为 9223。

源码：[run_sellersprite_workflow:1958](https://github.com/fbbing1123-afk/amazon-product-research/blob/1808741c8a4015d383ac0883e5f2a63d55fa162e/ecommerce-workflow-skill/modules/keyword_trends/sellersprite_playwright_runner.py#L1958)。相关函数还出现在该文件的登录、补采入口，以及 `product_research/run.py`、`review_research/run.py`。

**影响边界。** 当前很多 CLI 路径显式传入端口，或在新进程内读取配置；本项是同一进程复用函数时的隐患，不代表当前所有运行都会连接错误。

**实施范围。** 逐个核对相关函数调用链，将需要动态读取的函数默认值改为调用时解析。显式参数优先，省略参数时读取启动器保存的实际配置。保留无配置时的既有兼容回退，以及无效配置的明确报错。

**验收条件。**

- 先导入模块、再更新临时配置，不传端口调用时使用新端口。
- 显式传入端口时，配置不覆盖该值。
- 旧配置、无配置、非法端口和本机启动器选择端口场景保持兼容。
- 现有 `test_browser_runtime.py` 通过，并补上“导入后配置变化”的缺失场景。

## R05：重复函数定义

状态：`[ ] 已复核` · `[ ] 已实现` · `[ ] 已验收`

**位置与事实。** 对 143 个 Python 文件做 AST 扫描，确认以下顶层同名定义会发生覆盖：

| 文件 | 函数 | 基线定义行 |
| --- | --- | --- |
| `modules/keyword_trends/sellersprite_playwright_runner.py` | `ensure_amazon_delivery_zip` | 1273、1400、1508 |
| 同上 | `check_amazon_login_state` | 1627、1669 |
| 同上 | `require_amazon_login` | 1658、1731 |
| `modules/market_analysis/excel_market_report.py` | `clean_old_report_sheets` | 747、1101 |

上表文件均相对 `ecommerce-workflow-skill/`。后面的定义覆盖前面的定义，容易导致修复落在不执行的旧实现上。

**实施范围。** 先核对最后生效的实现、调用点及已有共享函数，再删除已被覆盖的旧实现。保留当前有效行为和对外名称；本项以消除覆盖为目的，不顺带改写邮编、登录或市场分析业务逻辑，也不启用已停用的旧流程。

**验收条件。**

- 以上每个函数只保留一个有效顶层定义。
- 导入名称及现有调用方式兼容，登录、邮编和相关报告清理行为不回退。
- 相关现有测试通过；用 AST 检查验证这些重复定义已消除。

## R06：为现有 Codex 接管提供故障证据索引

状态：`[ ] 已复核` · `[ ] 已实现` · `[ ] 已验收`

**位置与事实。** `Workflow.task()` 已提供阶段、原因、工作簿、业务上下文和恢复文档；命令日志也已经保存。评论下载的部分异常路径会保存 `failure.png`。这些都是现有能力。本项的缺口是：待办未统一关联具体失败命令、stdout/stderr、页面目标和恢复现场，页面证据的覆盖也不一致，Codex 接手时仍需自行寻找。

源码：[Workflow.task:235](https://github.com/fbbing1123-afk/amazon-product-research/blob/1808741c8a4015d383ac0883e5f2a63d55fa162e/ecommerce-workflow-skill/modules/shared/research_workflow.py#L235)、[评论下载失败取证:434](https://github.com/fbbing1123-afk/amazon-product-research/blob/1808741c8a4015d383ac0883e5f2a63d55fa162e/ecommerce-workflow-skill/modules/review_research/download_sellersprite_reviews.py#L434)。

**实施范围。** 在现有 `next-task.json` 上增加兼容的证据索引，复用现有日志和截图。首轮接入本清单涉及的关键词恢复、浏览器预检和评论下载异常出口；保存当前目标、失败动作、已有尝试、相关文件，以及可取得的最小页面摘要或截图。取证只读，不额外导航或点击，不读取或记录密码。无法采集页面时记录“证据不可用”及原因，保留原故障。

**验收条件。**

- Codex 从待办能直接定位具体失败日志和已存在的现场文件，不必先扫描整个缓存目录。
- 关键词或商品归属、阶段和已有尝试记录一致，不混入其他批次证据。
- 页面已关闭、CDP 断开、截图失败时，原故障和检查点仍正常写出。
- 保留 `run/accept/--retry` 和已有待办字段；不新增另一套模型调用或另一套调度器。
- 旧待办、旧 manifest 和已有成功检查点仍能使用。

## 本轮核对与后续验收依据

本轮未修改业务源码，也未运行真实 Amazon／卖家精灵采集。浏览器复现使用独立无头 Chrome、拦截后的本地模拟页面及临时数据，不连接项目登录浏览器。

- 143 个 Python 文件通过语法解析，并完成顶层重复定义扫描。
- 现有测试共运行 99 项：94 项通过、5 项按测试条件跳过，无失败。
- 第一组运行 53 项，跳过 1 项：统一调度、关键词恢复、Amazon 导航、浏览器端口、Amazon 访问状态。
- 第二组运行 46 项，跳过 4 项：Amazon 确认页、插件自动登录；其中插件登录包含隔离 Chrome 页面测试。
- 额外完成工作子进程超时、预检普通超时分类、验证码说明文字、普通通知弹窗、导入后端口配置变化的针对性复现。

后续每项完成后运行对应回归测试；全部完成后统一运行相关测试，并区分“隔离环境验证通过”和“真实业务验证通过”。真实业务验证只能依据当时实际提供的工作簿、账号、浏览器现场和执行结果记录。
