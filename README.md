# 稿纸猫（PagePaws）

<img src="src/DocBatchMaster.UI/Resources/PagePaws.png" width="110" align="right" alt="稿纸猫 PagePaws">

Windows 桌面程序：把 Word 文档或文件夹拖进来，勾选处理步骤，一次跑完，**原文件永不被修改**。

当前进度：**M0–M5 已完成**——引擎实测（Word + WPS 各 10/10）、界面骨架、深度查找替换、批量转 PDF、输出目录守卫、处理报告、崩溃日志、100 文件冒烟；M3 排版清洗包；M4a OpenXML 极速替换、提取原图、清理隐私元数据、另存为 .docx 与多步骤面板；M4b 双位数 EngineHost 进程外壳、JSON 行协议、引擎选择（Word→x64 宿主、WPS→x86 宿主）；M5 安装包、500×3 稳定性、使用说明与“关于”页；v0.2.0 安全加固（OpenXML 事务式保存/按部件校验、物理路径身份与 Junction 守卫）；v0.2.1 OpenXML 整包错误差异校验（保留 WPS 历史错误，只拦截编辑后的新增错误）；v0.2.2 修正基线采集时机、按范围保存、替换前磁盘刷新，并完善路径祖先身份链与收集器身份去重；v0.2.3 代码质量审查修复；**v0.3.0 功能深化（查找替换通配符/格式/范围/多规则、转 PDF/清理/水印/格式/图片/表格/元数据/提取图片高级选项、全部参数模板“基础区+高级折叠区”、设置 schema 与本地诊断导出）**；安装包 `dist/PagePaws-Setup-0.3.3.exe`；v0.3.1 为 v0.3.0 的全量审查修复（见 docs/发布说明.md）。纯 WPS 机器与无引擎机器两项外部环境真机验证**按用户决定暂缓，不阻塞发布**。

## 功能

- **全文档深度查找替换**：正文、页眉页脚、脚注尾注、批注、文本框（含页眉页脚里的、组合形状里的、画布里的），保留原格式；未命中不保存；修订模式有提示。
- **批量转 PDF**：输出不含批注和修订标记的打印版 PDF，与文档同名。
- **排版清洗包（M3）**：
  - 清理空段落与多余空格（保留含图片/分页/分节/形状/域的段落）；
  - 统一字体与段落格式（中西文字体、字号、字符单位首行缩进、行距，默认跳过标题样式）；
  - 文字/图片水印（页眉形状、衬于文字下方、固定名称防叠加）；
  - 统一图片宽度（正文嵌入式图片、锁定纵横比、小图不放大开关）；
  - 统一表格样式（默认网格型，兼容 Table Grid 等英文别名）。
- **OpenXML 路线（M4a）**：
  - 极速纯文本替换（只改 `.docx` 正文主部件，不含页眉页脚/脚注/批注，不启动引擎）；
  - 提取文档原图（输出到 `<文档名>_图片`，不覆盖已有文件，带图片清单 CSV）；
  - 清理隐私元数据（作者/公司/管理器/超链接基址/模板/自定义属性等）；
  - 另存为 `.docx`（用文档引擎把 `.doc/.rtf/.docm` 转换，供后续 OpenXML 步骤使用）。
- **多步骤面板**：增删、上移/下移、启用/禁用、开始前参数校验。
- **安全保护**：先复制到输出目录再处理；输出目录不能是源目录或它的上级；`~$` 锁文件、输出目录里的旧产物自动过滤；不同目录同名文件自动加序号；加密/损坏/改后缀的文件提前识别并给出原因。
- **处理报告**：CSV（UTF-8 BOM）写到输出目录 `_报告` 子目录。
- **日志**：`%LocalAppData%\PagePaws\logs`；设置保存在 `%LocalAppData%\PagePaws\settings.json`。

## 环境

- Windows，.NET SDK 11（目标框架 `net10.0-windows`）
- 文档引擎：Microsoft Word（64 位视图）或 WPS Writer（32 位视图）；两者都通过对应的 `EngineHost.x64.exe` / `EngineHost.x86.exe` 进程调用，界面自身固定 64 位
- 解决方案会同时构建两个 EngineHost 项目；界面在自身目录、`DBM_ENGINE_HOST_DIR` 环境变量或开发时仓库 `src/DocBatchMaster.EngineHost` 的 bin 目录里查找宿主 exe

## 构建与测试

```powershell
dotnet build DocBatchMaster.slnx
dotnet test tests/DocBatchMaster.Tests -a x64   # 单元测试 + 微软 Word 集成测试 + 100 文件冒烟
dotnet test tests/DocBatchMaster.Tests -a x86   # 单元测试 + WPS Writer 集成测试
```

两条测试通道都会真实启动后台引擎（隐藏窗口）；跑 x86 那一条前建议先保存并关闭自己打开的 WPS 文档。

## 发布

需要 .NET SDK 11 和 Inno Setup 6/7（用于生成安装包）。PowerShell 运行：

```powershell
./tools/Publish.ps1
```

- 发布目录：`publish/app`（`PagePaws.exe` + `hosts/x64/EngineHost.x64.exe` + `hosts/x86/EngineHost.x86.exe`）；
- 安装包：`dist/PagePaws-Setup-0.3.3.exe`（约 10.0 MB，框架依赖：目标机器缺 .NET 10 Desktop Runtime 时，安装程序会按顺序尝试多个下载源——NewLife 国内镜像 → Microsoft 官方主源 → Azure CDN → Azure Blob → GitHub Release 备用源；下载慢（低于 80 KB/s）或失败会自动切换，SHA256 校验后请求管理员授权安装；已有运行时直接跳过）；
- 安装包静默安装/启动/卸载已在本机验证；卸载会清理程序目录以及 `%LocalAppData%\PagePaws`（日志/设置），不删除输出目录里的处理结果。
- 使用说明见 [docs/使用说明.md](docs/使用说明.md)。

## 引擎实测工具

```powershell
dotnet build tools/EngineProbe -p:PlatformTarget=x64 -p:RuntimeIdentifier=win-x64 -t:Rebuild
dotnet build tools/EngineProbe -p:PlatformTarget=x86 -p:RuntimeIdentifier=win-x86 -t:Rebuild
tools/EngineProbe/bin/Debug/net10.0-windows/win-x64/EngineProbe.exe <工作目录>
tools/EngineProbe/bin/Debug/net10.0-windows/win-x86/EngineProbe.exe <工作目录>
```

`--prepare` 只造样本后退出；`--reuse <目录>` 直接使用已有样本（可做跨引擎对照）。实测结果见 [docs/引擎兼容性记录.md](docs/引擎兼容性记录.md)，原始日志在 `tests/fixtures/probe-*.log`。

## 文档

- [开发方案.md](开发方案.md)：设计决策、技术选型、安全清单、风险
- [开发计划.md](开发计划.md)：里程碑与任务状态
- [docs/引擎兼容性记录.md](docs/引擎兼容性记录.md)：类型层比对、COM 注册、运行时实测记录
- [docs/EngineHost协议.md](docs/EngineHost协议.md)：EngineHost 进程的 JSON 行协议、取消/崩溃重启机制
- [docs/OpenXML性能对比.md](docs/OpenXML性能对比.md)：极速替换与深度替换的性能/能力对比
- [docs/使用说明.md](docs/使用说明.md)：面向用户的操作说明与已知限制
- [docs/发布说明.md](docs/发布说明.md)：发布包结构、安装/卸载验证与待外部环境验证项
- [docs/v0.3路线图.md](docs/v0.3路线图.md)：v0.3 稳定性与产品化规划（暂不实施）
- [归档/](归档/)：过时版本的方案与计划

## 许可证

本项目采用 [MIT License](LICENSE)。
