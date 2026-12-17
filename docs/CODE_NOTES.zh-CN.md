# freeWordTools 代码说明

**项目类型：** Word VSTO 加载项（Ribbon）  
**目标框架：** .NET Framework 4.8；VSTO 4.0（`DefineConstants=VSTO40;UseOfficeInterop`）  
**程序集名：** `freeTools`；命名空间 `freeTools`  
**入口：** `freeTools.ThisAddIn`

---

## 一、文件结构

| 文件 | 职责 |
|---|---|
| `ThisAddIn.cs` / `ThisAddIn.Designer.cs` / `ThisAddIn.Designer.xml` | VSTO 加载项入口；`ThisAddIn_Startup` / `ThisAddIn_Shutdown` 目前为空，功能全在 Ribbon 按钮里 |
| `freeWordTools.cs` | Ribbon 逻辑：12 个按钮事件 + 隐藏内容查找/取消的辅助方法 |
| `freeWordTools.Designer.cs` / `freeWordTools.resx` | Ribbon 设计器：Tab `freeWordTools`，4 个组，12 个按钮 |
| `inputMetaData.cs` / `.Designer.cs` / `.resx` | WinForms 弹窗：两个输入框（作者、批注者）→ `Author` / `Commenter` 属性 |
| `Properties/AssemblyInfo.cs`、`Resources`、`Settings` | 程序集信息与应用资源/设置 |
| `freeWordTools.sln` / `freeWordTools.csproj` | 解决方案 / 项目（VS 的「Office/SharePoint 开发」工作负载） |

### Ribbon 结构（设计器）

```
Tab: freeWordTools
├── Group: AcceptAllRevisions   → selectFilesAAR / openedFilesAAR / currentFileAAR
├── Group: NumbersToText        → selectFilesNTT / openedFilesNTT / currentFileNTT
├── Group: UnhideContent        → selectFilesUHC / openedFilesUHC / currentFileUHC
└── Group: ModifyMetaData       → selectFilesMMD / openedFilesMMD / currentFileMMD
```

- 按钮 `Label` 是标识符串（如 `selectFilesAAR`）；
- `freeWordTools_Load` 里只给 3 个 AAR 按钮设了中文 `SuperTip` 提示；
- 12 个按钮的 `Click` 事件在 `freeWordTools.Designer.cs` 里绑定到 `freeWordTools.cs` 的对应方法。

---

## 二、关键实现

### AcceptAllRevisions（AAR）

| 方法 | 逻辑 |
|---|---|
| `btn_selectFilesAAR_Click` | 多选文件 → `Documents.Open(file)` → `doc.AcceptAllRevisions()` → `doc.Close(wdSaveChanges)` |
| `btn_openedFilesAAR_Click` | 遍历 `Application.Documents`，有修订（`Revisions.Count > 0`）就 `AcceptAllRevisions()`（不 Save） |
| `btn_currentFileAAR_Click` | `Application.ActiveDocument.AcceptAllRevisions()`（不 Save） |

### NumbersToText（NTT）

| 方法 | 逻辑 |
|---|---|
| `btn_selectFilesNTT_Click` | 逐份打开 → `foreach (List list in doc.Lists) list.ConvertNumbersToText();` → 保存关闭 |
| `btn_openFilesNTT_Click` | 已打开文档循环转换（不 Save） |
| `btn_currentFileNTT_Click` | 当前文档：临时 `TrackRevisions=false`、`ShowRevisions=false`、`ScreenUpdating=false`，转换后恢复；结尾多弹一个 `"隐藏内容已取消"` 提示（历史遗留） |

### UnhideContent（UHC）

- 辅助方法 **`UnhideHiddenContentInStory(Range range)`**：
  - `range.Find.Font.Hidden = 1`，`Find.Text = "*"`，`MatchWildcards = true`，`Forward/Wrap` 查找；
  - 找到就 `range.Font.Hidden = 0`，循环直到找不到；
  - 返回是否找到过（`found`）。
- 覆盖范围（三个按钮都按同一套）：
  - `doc.Content`（正文）
  - 每节 `Headers[wdHeaderFooterPrimary]`、`Headers[wdHeaderFooterFirstPage]`、`Footers[主/首页]`（存在才处理）
  - `doc.Shapes`：`msoTextBox` 的文本、`msoGroup` 组合里的文本框
- `btn_selectFilesUHC_Click` 打开文件→处理→`doc.Close(wdSaveChanges)`；
  `btn_openedFilesUHC_Click` 处理已打开文档后 `doc.Save()`；
  `btn_currentFileUHC_Click` 处理当前文档（不 Save）。

### ModifyMetaData（MMD）

- **`inputMetaData`** 弹窗：`Author`、`Commenter` 两个属性（来自两个 TextBox）；OK 时 `DialogResult = OK`。
- 三个按钮都先 `using (var inputForm = new inputMetaData()) { if (ShowDialog() == OK) ... }`；
- 处理逻辑：
  - `doc.BuiltInDocumentProperties["Author"].Value = newAuthor;`
  - `foreach (Comment comment in doc.Comments) comment.Author = newCommenter;`
  - 选文件版本逐份打开 → 改 → `doc.Save()` → 非当前活动文档才 `doc.Close()`；
  - 打开文档版本：遍历 `Application.Documents`，改后 `doc.Save()`；
  - 当前文档版本：改内存里的属性，**不 Save**；
  - 每个文件 `try/catch`，失败只弹错误，不影响其它文件。

---

## 三、已知问题 / 可改进点

1. **`currentFileNTT` 残留提示**：结束时多弹一个「隐藏内容已取消」（从 UHC 复制来的代码）；
2. **保存行为不一致**：`openedFiles*` 里除 UHC 外多数不 `Save()`，`currentFile*` 都不保存；
3. **`currentFileMMD` 不保存**（用户需手动保存）；
4. **Word 对象模型的限制**：代码注释里已写「批注 Author 可能不能直接改」；不同 Word 版本表现可能不同；
5. **Unhide 只认 Font.Hidden**：样式/颜色造成的"隐藏"不处理；
6. **批量慢**：逐个 `Documents.Open` / `Close`，大文档多时耗时（无进度条、无后台线程）；
7. **UI 文案未中文化**：Ribbon 标签仍是 `selectFilesAAR` 这类标识符；提示只有 AAR 三个有中文；
8. **异常处理**：`.Open()` 在 try 内，但个别操作（如 `Documents.Open` 失败）抛错后会中止该批次的剩余文档（部分方法在循环内 try，部分在整体 try）。

---

## 四、编译 / 调试

1. Visual Studio 打开 `freeWordTools.sln`（需安装「Office/SharePoint 开发」工作负载 + .NET Framework 4.8 开发工具）；
2. 确认引用里的 Word Interop 版本与本机 Office 匹配；
3. F5（调试）会启动 Word 并加载加载项；在 freeWordTools 选项卡操作；
4. 发布：项目 → 发布 → ClickOnce（生成 `.vsto` 安装程序），或生成后在 bin\ 里找安装包分发。

> 这是 VSTO 加载项：不能脱离 Word 运行，也不能像普通 exe 那样双击。

---

## 五、修改指引

| 想改什么 | 改哪里 |
|---|---|
| 加/改按钮 | `freeWordTools.Designer.cs`（Ribbon 设计器）＋ `freeWordTools.cs` 对应事件方法 |
| 加/改隐藏内容处理范围 | UHC 相关方法（可抽公共方法复用） |
| 改弹窗字段 | `inputMetaData.cs` / Designer / resx |
| 改保存行为 | 各 `btn_*` 方法里的 `doc.Save()` / `doc.Close(wdSaveChanges)` |
| 改提示文案 | `MessageBox.Show(...)` 和各按钮 `SuperTip` |
