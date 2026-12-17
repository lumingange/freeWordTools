# freeWordTools

一个 **Word VSTO 加载项**（Ribbon 功能区），给翻译 / 本地化流程做 Word 文档的批量预处理：

- 接受所有修订（AcceptAllRevisions）
- 自动编号转文本（NumbersToText）
- 取消隐藏内容（UnhideContent）
- 修改作者 / 批注者（ModifyMetaData）

**English:** [README_EN.md](README_EN.md)

## 功能区

Word 启动后功能区会多一个 **freeWordTools** 选项卡，4 个按钮组：

| 组 | 按钮（标签） | 作用 |
|---|---|---|
| **AcceptAllRevisions** | `selectFilesAAR` | 选择多个 Word 文件 → 接受全部修订并保存 |
| | `openedFilesAAR` | 对所有已打开的文档接受全部修订 |
| | `currentFileAAR` | 对当前文档接受全部修订 |
| **NumbersToText** | `selectFilesNTT` | 选择文件 → 编号（自动编号）转文本并保存 |
| | `openedFilesNTT` | 对所有已打开文档 → 编号转文本 |
| | `currentFileNTT` | 对当前文档 → 编号转文本 |
| **UnhideContent** | `selectFilesUHC` | 选择文件 → 取消隐藏内容并保存 |
| | `openedFilesUHC` | 对所有已打开文档 → 取消隐藏并保存 |
| | `currentFileUHC` | 对当前文档 → 取消隐藏内容 |
| **ModifyMetaData** | `selectFilesMMD` | 选择文件 + 弹窗填「作者 / 批注者」→ 修改并保存 |
| | `openedFilesMMD` | 对已打开文档改作者 / 批注者 |
| | `currentFileMMD` | 对当前文档改作者 / 批注者 |

**什么是「取消隐藏内容」**：找出 Word 里字体设为「隐藏」的文字（正文、页眉页脚、文本框及组合对象里），
把它们改回可见。对译前处理常见：隐藏文字原本在 memoQ 里可能不导入或造成差异。

## 环境要求

- Windows
- Microsoft Word（桌面版，支持 VSTO 的版本即可）
- .NET Framework 4.8
- VSTO 4.0 运行时（生成/运行加载项需要）

## 安装 / 启动

VSTO 加载项需要先编译（见下）或使用发布出来的安装包：

1. 用 Visual Studio 打开 `freeWordTools.sln`（需要「Office/SharePoint 开发」工作负载）；
2. 生成 / 发布（ClickOnce `.vsto`），安装生成的安装程序；
3. 启动 Word，功能区出现 **freeWordTools** 选项卡。

> 项目是 **VSTO Word 加载项**（不是普通 exe）；不能直接双击运行，需要 Word 宿主环境。

## 仓库结构

| 路径 | 说明 |
|---|---|
| `freeWordTools.sln` / `freeWordTools.csproj` | 解决方案 / 项目文件 |
| `ThisAddIn.cs`、`ThisAddIn.Designer.cs`、`ThisAddIn.Designer.xml` | VSTO 加载项入口（Startup/Shutdown） |
| `freeWordTools.cs`、`freeWordTools.Designer.cs`、`freeWordTools.resx` | Ribbon 功能区与 12 个按钮的事件处理 |
| `inputMetaData.cs`、`inputMetaData.Designer.cs`、`inputMetaData.resx` | 「作者 / 批注者」输入弹窗 |
| `Properties/` | AssemblyInfo、资源、设置 |
| `docs/USAGE.zh-CN.md` | 使用说明（中文） |
| `docs/CODE_NOTES.zh-CN.md` | 代码说明（结构、函数、已知问题） |

## 文档

- [docs/USAGE.zh-CN.md](docs/USAGE.zh-CN.md) — 使用说明（中文）
- [docs/CODE_NOTES.zh-CN.md](docs/CODE_NOTES.zh-CN.md) — 代码说明

## 已知问题 / 注意

- 默认直接完成操作并保存；**大范围批量改文档前请先备份**，操作无法撤销；
- `selectFiles*` 会直接打开并保存你选中的文件；
- `currentFileMMD` 改完不自动保存，需要手动保存文档；
- `currentFileNTT` 结束时会多弹一个「隐藏内容已取消」提示（历史遗留文案）；
- 「取消隐藏内容」只处理字体 Hidden 属性（正文/页眉页脚/文本框/组合内文本框），不覆盖所有可能的隐藏形式；
- 代码注释里提到 Word 对象模型对「批注作者」的修改支持有限，个别版本可能不生效或抛错。

详细见 [docs/CODE_NOTES.zh-CN.md](docs/CODE_NOTES.zh-CN.md)。

## 许可

[MIT](LICENSE)
