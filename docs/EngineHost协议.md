# EngineHost 进程协议（M4b.2）

## 两个宿主进程

- `src/DocBatchMaster.EngineHost/Program.cs` 是唯一的一份源码。
- `EngineHost.X64/EngineHost.X64.csproj` 编出 `EngineHost.x64.exe`（64 位进程 → 64 位注册表视图 → 微软 Word）。
- `EngineHost.X86/EngineHost.X86.csproj` 编出 `EngineHost.x86.exe`（32 位进程 → 32 位视图 → WPS Writer）。
- 开发与发布均为框架依赖（`SelfContained=false`）；`tools/Publish.ps1` 产出精简安装包，目标机器缺少 .NET 10 Desktop Runtime 时由安装程序自动联网下载官方运行时并静默安装。宿主只做“对一个文件执行一个处理器操作”，不负责复制/串联/报告。
- UI 里的 `EngineHostRouter` 按 `EngineSelector` 的结果选宿主位数并启动/复用进程；找不到宿主 exe 时给出明确提示，路线 1（文档引擎）步骤不作为可选项列出。

## 传输

- stdin / stdout：UTF-8 JSON 行协议，**一行一条消息**（`\n` 分隔），不用 BOM。
- stdout 只允许出现协议响应；宿主的日志/诊断写 stderr。
- 两端字段统一 camelCase（`EngineHostJson.Options`），中文不转义。
- `id`：每个请求由 UI 用递增整数生成；响应带回同一个 `id`，UI 按 `id` 配对等待者。

## 请求（UI → 宿主）

```json
{"id":1,"op":"execute","processor":"word.deep_replace","options":{"findText":"旧","replaceText":"新"},"file":"C:\\输出\\副本.docx","originalPath":"C:\\输入\\原.docx","outputDirectory":"C:\\输出"}
```

| 字段 | 说明 |
|---|---|
| `id` | 请求编号（正整数） |
| `op` | `execute` / `cancel` / `engine_info` / `shutdown` |
| `processor` | execute 必填，处理器 Id（如 `word.deep_replace`、`word.to_pdf`、`word.cleanup`；按 Id 在宿主里分发） |
| `options` | 处理器参数对象的 JSON；缺省时用 `CreateDefaultOptions()` |
| `file` | 工作副本路径（当前要处理的文件） |
| `originalPath` | 原文件路径（只用于处理器上下文，不会修改它） |
| `outputDirectory` | 输出目录 |
| `targetId` | 仅 `cancel` 使用：要取消的 execute 请求的 `id` |

`engine_info` 示例：`{"id":2,"op":"engine_info"}`
`cancel` 示例：`{"id":3,"op":"cancel","targetId":1}`
`shutdown` 示例：`{"id":4,"op":"shutdown"}`

## 响应（宿主 → UI）

通用字段：`id`、`type`、`ok`、`skipped`、`message`、`outputFilePath`、`phase`、`error`、`product`、`version`、`processId`。

| `type` | 含义 |
|---|---|
| `result` | 处理器执行完成：`ok`/`skipped`/`message`/`outputFilePath` 对应 `ProcessResult` |
| `progress` | 进度消息（目前是 `phase:"started"`；UI 客户端忽略不影响结果） |
| `error` | 宿主/处理器异常：`error` 是可以直接展示的原因（如未知处理器、参数解析失败、引擎不可用） |
| `cancelled` | 执行被取消 |
| `cancel_ack` | cancel 请求已受理（目标任务不存在也算 ok） |
| `engine_info` | 返回 `product` / `version` / `processId`（实际启动的引擎信息） |
| `shutdown_ack` | 宿主即将退出 |

示例：

```json
{"id":1,"type":"progress","ok":true,"phase":"started"}
{"id":1,"type":"result","ok":true,"skipped":false,"message":"已替换 1 处","outputFilePath":"C:\\输出\\副本.docx"}
{"id":1,"type":"error","ok":false,"error":"文档受密码保护，无法处理"}
```

## 取消、崩溃与重启

- UI 侧 `EngineHostClient.ExecuteAsync` 在请求行写出后才挂在取消令牌上：取消时发 `cancel`（新 id，`targetId` 指向执行请求），并让等待者以 `OperationCanceledException` 结束；宿主收到后取消对应处理器令牌（文档引擎的取消宽限由 `WordComHost` 看门狗处理，3 秒内结束引擎）。
- 宿主进程被外部杀掉时：客户端读循环看到管道关闭，所有未完成的请求以 `EngineHostException` 结束，消息里写明“文档引擎宿主进程已退出（退出码 …）；下一个任务会重新启动宿主”。**下一次调用会自动启动新的宿主进程**。
- 宿主用 Windows Job Object 包住它启动的 Word/WPS 进程（`JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE`），即使宿主被强杀，系统也会结束这些 DCOM 拉起的 `/Automation` 引擎进程，不留下孤儿进程占用文档。
- 取消/等待超时不会让 UI 崩溃；每个文件的结果仍由调度器记录为失败/取消，其余文件继续。

## 处理器集合

宿主启动时扫描 `DocBatchMaster.Engines` 程序集里“构造函数接收 `WordComHost`”的 `IFileProcessor`，按 `processor.Id` 建立分发表的；新增一个文档引擎处理器不需要改宿主代码。OpenXML 处理器不启动引擎，直接在 UI 进程内运行。
