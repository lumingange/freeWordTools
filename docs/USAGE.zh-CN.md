# freeWordTools 使用说明

**类型：** Word VSTO 加载项（功能区 Ribbon）  
**适用：** 译前 / 译后 Word 文档批量处理

> ⚠️ **批量操作前请先备份文档。** 这些功能会直接修改并保存文件（详见各功能说明），无法撤销。

---

## 一、功能区在哪

Word 启动后，功能区多一个 **freeWordTools** 选项卡，里面有 4 组按钮：

```
AcceptAllRevisions      selectFilesAAR    openedFilesAAR    currentFileAAR
NumbersToText           selectFilesNTT    openedFilesNTT    currentFileNTT
UnhideContent           selectFilesUHC    openedFilesUHC    currentFileUHC
ModifyMetaData          selectFilesMMD    openedFilesMMD    currentFileMMD
```

**按钮命名规则：**

```
selectFiles*   → 弹出文件选择框（可多选），处理选中的文件
openedFiles*   → 处理当前在 Word 里打开的所有文档
currentFile*   → 只处理当前活动文档
```

---

## 二、四个功能

### 1. AcceptAllRevisions —— 接受所有修订

| 按钮 | 作用 |
|---|---|
| `selectFilesAAR` | 选文件 → 逐份打开，接受全部修订，**保存并关闭** |
| `openedFilesAAR` | 对所有已打开文档接受全部修订（**不自动保存**，需手动保存） |
| `currentFileAAR` | 对当前文档接受全部修订（不自动保存） |

工具提示（鼠标悬停）：`接受所有已经打开文档中的修订。` 等。

### 2. NumbersToText —— 编号转文本

把 Word 的自动编号（列表编号）转成普通文字（`ConvertNumbersToText`）。

| 按钮 | 作用 |
|---|---|
| `selectFilesNTT` | 选文件 → 逐份把编号转文本，**保存并关闭** |
| `openedFilesNTT` | 对已打开文档把编号转文本（不自动保存） |
| `currentFileNTT` | 对当前文档把编号转文本（临时关掉修订显示/屏幕更新，做完恢复；不自动保存） |

> **为什么用**：memoQ 导入 Word 时自动编号可能被丢掉或对不上；转成文本后编号可见。
> **注意**：转文本后编号不再是"自动编号"，之后的排版/编号连续性会变化，这是预期结果。

### 3. UnhideContent —— 取消隐藏内容

找出字体属性为「隐藏」的文字，把它们改回可见。

**处理范围：**

```
· 正文
· 页眉 / 页脚（主页眉页脚、首页页眉页脚）
· 文本框（含组合对象里的文本框）
```

| 按钮 | 作用 |
|---|---|
| `selectFilesUHC` | 选文件 → 逐份取消隐藏，**保存并关闭** |
| `openedFilesUHC` | 对已打开文档取消隐藏并**保存** |
| `currentFileUHC` | 对当前文档取消隐藏内容 |

> 注意：只查"字体隐藏"（Font.Hidden）这一种形式，不覆盖其它隐藏方式（如某些样式/颜色隐藏）。
> 如果文件里没有隐藏内容，不会报错，也会正常弹出完成提示。

### 4. ModifyMetaData —— 修改作者 / 批注者

选择一个弹窗，填两个值：

```
作者（Author）       → 写入文档属性「作者」：doc.BuiltInDocumentProperties["Author"]
批注者（Commenter）  → 写入每一条批注的 Author：comment.Author
```

| 按钮 | 作用 |
|---|---|
| `selectFilesMMD` | 选文件 + 填弹窗 → 逐份修改，保存；当前活动文档保持打开，其它关闭 |
| `openedFilesMMD` | 填弹窗 → 对已打开文档修改并保存 |
| `currentFileMMD` | 填弹窗 → 对当前文档修改（**不自动保存**，需手动保存） |

> Word 对象模型对「批注作者」的修改支持可能随版本不同而表现不同；
> 如果某条批注改不了，会弹错误但对其它文件继续处理。

---

## 三、操作步骤（以 selectFilesAAR 为例）

```
1. 备份要处理的文档
2. Word 打开 → 功能区 freeWordTools → AcceptAllRevisions 组 → 点 selectFilesAAR
3. 在文件选择框里多选 .docx / .doc 文件 → 打开
4. 等待处理（逐份打开→处理→保存→关闭）
5. 弹窗「所有选中的文档的修订已被接受！」→ OK
```

---

## 四、注意事项

| 事项 | 说明 |
|---|---|
| 文件类型 | 文件选择框过滤为 `.docx`、`.doc` |
| 大文件/批量慢 | 逐份打开 Word 文档，速度取决于 Word 打开/保存时间 |
| 有异常 | 弹窗报错，不影响其他文件 |
| 源文档打开着 | 选文件处理时，如果该文件已在 Word 中打开，可能冲突，建议先关掉 |
| 保存行为 | `selectFiles*` 保存关闭；`openedFiles*` 除 UHC 外多不自动保存；`currentFile*` 均不保存（请手动保存） |
| 撤销 | 无撤销功能，先备份 |

---

## 五、已知问题（历史遗留）

- `currentFileNTT` 结束时多弹一个「隐藏内容已取消」提示（复制代码残留），不影响功能；
- `currentFileMMD` 改完不自动保存；
- `openedFiles*` 那几个多数不调用 Save，需要手动保存文档；
- 代码里对批注作者的修改有注释「Word 对象模型可能不允许直接修改」，遇到个别版本不生效属已知。

（欢迎提 issue 或直接改代码提 PR。）
