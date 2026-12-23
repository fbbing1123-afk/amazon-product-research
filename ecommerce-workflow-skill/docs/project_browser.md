# 项目专用浏览器强制规则

这是本项目的硬性运行门禁。涉及 Amazon、卖家精灵、评论下载、关键词反查、类目截图、市场报告或商品详情补采时，必须使用项目专用浏览器；普通 Chrome、普通 Edge、当前用户正在使用的浏览器窗口都不能替代。

## 唯一允许的启动方式

从项目目录执行：

```powershell
powershell -ExecutionPolicy Bypass -File ecommerce-workflow-skill/scripts/open_sellersprite_login_browser.ps1 -Site US
```

脚本会读取并复用项目配置文件 `.workflow-state/sellersprite/browser-config.json`，保留项目自己的插件、登录态、`profile_dir` 和 CDP 端口。已运行的同一配置优先复用；项目浏览器关闭后，也必须重新运行这个脚本，不能直接打开普通浏览器继续任务。

## 启动前必须核验的 5 项

在任何业务页面操作前，当前 AI 必须读取 `browser-config.json`，并核对：

1. `profile_dir`：是本项目专用配置目录，不是普通 Chrome 的 `User Data` 或其它任务目录。
2. `browser_path`：是实际启动的 Chrome/Edge 可执行文件路径。
3. `port`：使用配置记录的实际端口，不能猜测或固定使用 9223。
4. `cdp_url` / `debugger_address`：与实际端口一致，且 `http://127.0.0.1:<port>/json/version` 能返回 `webSocketDebuggerUrl`。
5. 端口进程归属：监听该端口的浏览器进程命令行必须包含与 `profile_dir` 完全一致的 `--user-data-dir`。

仅端口能访问、页面看起来像 Amazon、或当前 Chrome 已登录，均不能证明这是项目浏览器。端口进程与配置目录不一致时，立即停止业务操作，重新运行项目启动脚本；不得继续复用该页面。

## 明确禁止的替代操作

- 不得使用 Computer Use、`createBrowserTab` 或普通 Chrome/Edge窗口新建 Amazon 或卖家精灵页面来代替项目浏览器。
- 不得把当前用户浏览器的登录态、插件状态或标签页当作项目浏览器状态。
- 不得猜测端口、手工绑定未知 CDP 端口，或仅因为 URL 正确就继续操作。
- 不得关闭项目浏览器后直接重新打开普通 Chrome；必须通过项目启动脚本恢复同一配置。
- 不得在项目浏览器未通过上述 5 项核验时下载评论、反查关键词、截图或写入报告。

## 发现异常时的处理顺序

1. 停止当前业务动作，保留检查点和已有文件。
2. 重新读取 `.workflow-state/sellersprite/browser-config.json`。
3. 执行 `open_sellersprite_login_browser.ps1`，让脚本复用或启动正确配置，并再次核验端口进程归属。
4. 只在核验通过后恢复原任务；不要新开普通浏览器绕过连接问题。
5. 如果配置缺失、端口归属不一致或无法确认登录态，记录具体原因并暂停需要浏览器的阶段；可以继续不依赖浏览器的本地分析和文件整理。

这条规则优先于任何临时操作习惯。误用普通浏览器属于运行失败，不能把由此产生的登录冲突、插件缺失或抓取失败归因于 Amazon 数据本身。
