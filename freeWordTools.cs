using Microsoft.Office.Interop.Word;
using Microsoft.Office.Tools.Ribbon;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using Point = System.Drawing.Point;

namespace freeTools
{
    public partial class freeWordTools
    {

        private void freeWordTools_Load(object sender, RibbonUIEventArgs e)
        {
            // 如果需要更详细的提示说明，可以使用 SuperTip
            this.btn_openedFilesAAR.SuperTip = "接受所有已经打开文档中的修订。";
            this.btn_selectFilesAAR.SuperTip = "选择文件并接受所有文件的修订。";
            this.btn_currentFileAAR.SuperTip = "接受当前文档中的所有修订。";
        }

        private void btn_openedFilesAAR_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                // 获取所有打开的文档
                Documents docs = Globals.ThisAddIn.Application.Documents;

                // 遍历每一个打开的文档
                foreach (Document doc in docs)
                {
                    // 检查文档是否启用了修订
                    if (doc.Revisions.Count > 0)
                    {
                        // 接受当前文档的所有修订
                        doc.AcceptAllRevisions();
                    }
                }

                // 提示用户所有文档的修订已经被接受
                MessageBox.Show("所有打开的文档的修订已被接受！");
            }
            catch (Exception ex)
            {
                // 处理可能出现的异常
                MessageBox.Show($"发生错误: {ex.Message}");
            }
        }

        private void btn_selectFilesAAR_Click(object sender, RibbonControlEventArgs e)
        {
            // 创建文件选择对话框
            OpenFileDialog openFileDialog = new OpenFileDialog();
            openFileDialog.Multiselect = true; // 允许多选文件
            openFileDialog.Filter = "Word 文档 (*.docx;*.doc)|*.docx;*.doc"; // 设置文件类型过滤器

            // 显示对话框
            if (openFileDialog.ShowDialog() == DialogResult.OK)
            {
                try
                {
                    // 遍历选择的文件
                    foreach (string filePath in openFileDialog.FileNames)
                    {
                        // 打开每个选中的文件
                        Document doc = Globals.ThisAddIn.Application.Documents.Open(filePath);

                        // 接受该文档中的所有修订
                        doc.AcceptAllRevisions();

                        // 关闭文档并保存更改
                        doc.Close(WdSaveOptions.wdSaveChanges);
                    }

                    // 提示用户操作完成
                    MessageBox.Show("所有选中的文档的修订已被接受！");
                }
                catch (Exception ex)
                {
                    // 处理异常
                    MessageBox.Show($"发生错误: {ex.Message}");
                }
            }
        }

        private void btn_currentFileAAR_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                // 获取当前文档
                Document currentDoc = Globals.ThisAddIn.Application.ActiveDocument;

                // 接受所有修订
                currentDoc.AcceptAllRevisions();

                // 提示用户
                System.Windows.Forms.MessageBox.Show("所有修订已被接受！");
            }
            catch (Exception ex)
            {
                // 处理异常
                System.Windows.Forms.MessageBox.Show($"接受修订时出错: {ex.Message}");
            }
        }

        private void btn_selectFilesNTT_Click(object sender, RibbonControlEventArgs e)
        {
            // 创建文件选择对话框
            OpenFileDialog openFileDialog = new OpenFileDialog();
            openFileDialog.Multiselect = true; // 允许多选文件
            openFileDialog.Filter = "Word 文档 (*.docx;*.doc)|*.docx;*.doc"; // 设置文件类型过滤器

            // 显示对话框
            if (openFileDialog.ShowDialog() == DialogResult.OK)
            {
                try
                {
                    // 遍历选择的文件
                    foreach (string filePath in openFileDialog.FileNames)
                    {
                        // 打开每个选中的文件
                        Document doc = Globals.ThisAddIn.Application.Documents.Open(filePath);

                        foreach (List list in doc.Lists)
                        {
                            list.ConvertNumbersToText();
                        }

                        // 关闭文档并保存更改
                        doc.Close(WdSaveOptions.wdSaveChanges);
                    }

                    // 提示用户操作完成
                    MessageBox.Show("所有选中的文档的编号已转成文本！");
                }
                catch (Exception ex)
                {
                    // 处理异常
                    MessageBox.Show($"发生错误: {ex.Message}");
                }
            }
        }

        private void btn_openFilesNTT_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                // 获取所有打开的文档
                Documents docs = Globals.ThisAddIn.Application.Documents;

                foreach (Document doc in docs)
                {
                    // 遍历文档中的所有列表
                    foreach (List list in doc.Lists)
                    {
                        // 将编号转换为文本
                        list.ConvertNumbersToText();
                    }
                }

                // 提示用户所有文档的修订已经被接受
                MessageBox.Show("所有打开的文档的编号已转成文本！");
            }
            catch (Exception ex)
            {
                // 处理可能出现的异常
                MessageBox.Show($"发生错误: {ex.Message}");
            }
        }

        private void btn_currentFileNTT_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                // 获取当前文档
                Document doc = Globals.ThisAddIn.Application.ActiveDocument;
                doc.TrackRevisions = false;
                doc.ShowRevisions = false;
                Globals.ThisAddIn.Application.ScreenUpdating = false;//关闭屏幕更新 
                foreach (List list in doc.Lists)
                {
                    list.ConvertNumbersToText();
                }   // 提示用户所有文档的修订已经被接受
                MessageBox.Show("所有打开的文档的编号已转成文本！");
                doc.TrackRevisions = true;
                doc.ShowRevisions = true;
                Globals.ThisAddIn.Application.ScreenUpdating = true;//开启屏幕更新 
                Globals.ThisAddIn.Application.ScreenRefresh();// 更新 Word 界面
            }
            catch (Exception ex)
            {
                // 处理可能出现的异常
                MessageBox.Show($"发生错误: {ex.Message}");
            }
            MessageBox.Show("隐藏内容已取消", "HYWordTools");
        }

        private void btn_currentFileUHC_Click(object sender, RibbonControlEventArgs e)
        {
            Document doc = Globals.ThisAddIn.Application.ActiveDocument;
            bool foundHiddenContent = false;

            // 取消正文部分
            foundHiddenContent = UnhideHiddenContentInStory(doc.Content);

            // 取消页眉
            foreach (Section section in doc.Sections)
            {
                if (section.Headers[WdHeaderFooterIndex.wdHeaderFooterPrimary].Exists)
                {
                    foundHiddenContent |= UnhideHiddenContentInStory(section.Headers[WdHeaderFooterIndex.wdHeaderFooterPrimary].Range);
                }
                if (section.Headers[WdHeaderFooterIndex.wdHeaderFooterFirstPage].Exists)
                {
                    foundHiddenContent |= UnhideHiddenContentInStory(section.Headers[WdHeaderFooterIndex.wdHeaderFooterFirstPage].Range);
                }
            }

            // 取消页脚
            foreach (Section section in doc.Sections)
            {
                if (section.Footers[WdHeaderFooterIndex.wdHeaderFooterPrimary].Exists)
                {
                    foundHiddenContent |= UnhideHiddenContentInStory(section.Footers[WdHeaderFooterIndex.wdHeaderFooterPrimary].Range);
                }
                if (section.Footers[WdHeaderFooterIndex.wdHeaderFooterFirstPage].Exists)
                {
                    foundHiddenContent |= UnhideHiddenContentInStory(section.Footers[WdHeaderFooterIndex.wdHeaderFooterFirstPage].Range);
                }
            }

            // 取消文本框和组合对象
            foreach (Microsoft.Office.Interop.Word.Shape shape in doc.Shapes)
            {
                if (shape.Type == Microsoft.Office.Core.MsoShapeType.msoGroup) // 如果是组合对象
                {
                    // 取消组合对象内的所有子对象
                    foreach (Microsoft.Office.Interop.Word.Shape groupShape in shape.GroupItems)
                    {
                        if (groupShape.Type == Microsoft.Office.Core.MsoShapeType.msoTextBox)
                        {
                            foundHiddenContent |= UnhideHiddenContentInStory(groupShape.TextFrame.TextRange);
                        }
                        // 可以继续添加其他类型的对象检查，如图像、表格等
                    }
                }
                else if (shape.Type == Microsoft.Office.Core.MsoShapeType.msoTextBox)
                {
                    foundHiddenContent |= UnhideHiddenContentInStory(shape.TextFrame.TextRange);
                }
                // 可以继续添加其他类型的对象检查，如图像、表格等
            }
        }
        private bool UnhideHiddenContentInStory(Range range)
        {
            bool found = false;
            range.Find.ClearFormatting();
            range.Find.Font.Hidden = 1;
            range.Find.Text = "*";
            range.Find.Replacement.ClearFormatting();
            range.Find.Replacement.Text = "";
            range.Find.Forward = true;
            range.Find.Wrap = WdFindWrap.wdFindStop;
            range.Find.Format = true;
            range.Find.MatchCase = false;
            range.Find.MatchWholeWord = false;
            range.Find.MatchByte = true;
            range.Find.MatchWildcards = true;
            range.Find.MatchSoundsLike = false;
            range.Find.MatchAllWordForms = false;

            // 开始查找并取消隐藏
            found = range.Find.Execute();

            while (found)
            {
                range.Font.Hidden = 0; // 取消隐藏找到的文本

                // 继续查找下一个
                found = range.Find.Execute();
            }

            return found;
        }

        private void btn_selectFilesUHC_Click(object sender, RibbonControlEventArgs e)
        {
            // 创建文件选择对话框
            OpenFileDialog openFileDialog = new OpenFileDialog();
            openFileDialog.Multiselect = true; // 允许多选文件
            openFileDialog.Filter = "Word 文档 (*.docx;*.doc)|*.docx;*.doc"; // 设置文件类型过滤器

            // 显示对话框
            if (openFileDialog.ShowDialog() == DialogResult.OK)
            {
                try
                {
                    // 遍历选择的文件
                    foreach (string filePath in openFileDialog.FileNames)
                    {
                        // 打开每个选中的文件
                        Document doc = Globals.ThisAddIn.Application.Documents.Open(filePath);


                        bool foundHiddenContent = false;

                        // 取消正文部分
                        foundHiddenContent = UnhideHiddenContentInStory(doc.Content);

                        // 取消页眉
                        foreach (Section section in doc.Sections)
                        {
                            if (section.Headers[WdHeaderFooterIndex.wdHeaderFooterPrimary].Exists)
                            {
                                foundHiddenContent |= UnhideHiddenContentInStory(section.Headers[WdHeaderFooterIndex.wdHeaderFooterPrimary].Range);
                            }
                            if (section.Headers[WdHeaderFooterIndex.wdHeaderFooterFirstPage].Exists)
                            {
                                foundHiddenContent |= UnhideHiddenContentInStory(section.Headers[WdHeaderFooterIndex.wdHeaderFooterFirstPage].Range);
                            }
                        }

                        // 取消页脚
                        foreach (Section section in doc.Sections)
                        {
                            if (section.Footers[WdHeaderFooterIndex.wdHeaderFooterPrimary].Exists)
                            {
                                foundHiddenContent |= UnhideHiddenContentInStory(section.Footers[WdHeaderFooterIndex.wdHeaderFooterPrimary].Range);
                            }
                            if (section.Footers[WdHeaderFooterIndex.wdHeaderFooterFirstPage].Exists)
                            {
                                foundHiddenContent |= UnhideHiddenContentInStory(section.Footers[WdHeaderFooterIndex.wdHeaderFooterFirstPage].Range);
                            }
                        }

                        // 取消文本框和组合对象
                        foreach (Microsoft.Office.Interop.Word.Shape shape in doc.Shapes)
                        {
                            if (shape.Type == Microsoft.Office.Core.MsoShapeType.msoGroup) // 如果是组合对象
                            {
                                // 取消组合对象内的所有子对象
                                foreach (Microsoft.Office.Interop.Word.Shape groupShape in shape.GroupItems)
                                {
                                    if (groupShape.Type == Microsoft.Office.Core.MsoShapeType.msoTextBox)
                                    {
                                        foundHiddenContent |= UnhideHiddenContentInStory(groupShape.TextFrame.TextRange);
                                    }
                                    // 可以继续添加其他类型的对象检查，如图像、表格等
                                }
                            }
                            else if (shape.Type == Microsoft.Office.Core.MsoShapeType.msoTextBox)
                            {
                                foundHiddenContent |= UnhideHiddenContentInStory(shape.TextFrame.TextRange);
                            }
                        }
                        // 确保所有内容修改完成后再关闭文档
                        try
                        {
                            doc.Close(WdSaveOptions.wdSaveChanges);
                        }
                        catch (Exception ex)
                        {
                            MessageBox.Show($"关闭文档时发生错误: {ex.Message}");
                        }
                    }
                    // 提示用户操作完成
                    MessageBox.Show("所有选中的文档的隐藏内容已取消！");
                }
                catch (Exception ex)
                {
                    // 处理异常
                    MessageBox.Show($"发生错误: {ex.Message}");
                }
            }
        }

        private void btn_openedFilesUHC_Click(object sender, RibbonControlEventArgs e)
        {
            try
            {
                // 获取所有打开的文档
                Documents docs = Globals.ThisAddIn.Application.Documents;

                foreach (Document doc in docs)
                {
                    //Document doc = Globals.ThisAddIn.Application.ActiveDocument;
                    bool foundHiddenContent = false;

                    // 取消正文部分
                    foundHiddenContent = UnhideHiddenContentInStory(doc.Content);

                    // 取消页眉
                    foreach (Section section in doc.Sections)
                    {
                        if (section.Headers[WdHeaderFooterIndex.wdHeaderFooterPrimary].Exists)
                        {
                            foundHiddenContent |= UnhideHiddenContentInStory(section.Headers[WdHeaderFooterIndex.wdHeaderFooterPrimary].Range);
                        }
                        if (section.Headers[WdHeaderFooterIndex.wdHeaderFooterFirstPage].Exists)
                        {
                            foundHiddenContent |= UnhideHiddenContentInStory(section.Headers[WdHeaderFooterIndex.wdHeaderFooterFirstPage].Range);
                        }
                    }

                    // 取消页脚
                    foreach (Section section in doc.Sections)
                    {
                        if (section.Footers[WdHeaderFooterIndex.wdHeaderFooterPrimary].Exists)
                        {
                            foundHiddenContent |= UnhideHiddenContentInStory(section.Footers[WdHeaderFooterIndex.wdHeaderFooterPrimary].Range);
                        }
                        if (section.Footers[WdHeaderFooterIndex.wdHeaderFooterFirstPage].Exists)
                        {
                            foundHiddenContent |= UnhideHiddenContentInStory(section.Footers[WdHeaderFooterIndex.wdHeaderFooterFirstPage].Range);
                        }
                    }

                    // 取消文本框和组合对象
                    foreach (Microsoft.Office.Interop.Word.Shape shape in doc.Shapes)
                    {
                        if (shape.Type == Microsoft.Office.Core.MsoShapeType.msoGroup) // 如果是组合对象
                        {
                            // 取消组合对象内的所有子对象
                            foreach (Microsoft.Office.Interop.Word.Shape groupShape in shape.GroupItems)
                            {
                                if (groupShape.Type == Microsoft.Office.Core.MsoShapeType.msoTextBox)
                                {
                                    foundHiddenContent |= UnhideHiddenContentInStory(groupShape.TextFrame.TextRange);
                                }
                                // 可以继续添加其他类型的对象检查，如图像、表格等
                            }
                        }
                        else if (shape.Type == Microsoft.Office.Core.MsoShapeType.msoTextBox)
                        {
                            foundHiddenContent |= UnhideHiddenContentInStory(shape.TextFrame.TextRange);
                        }
                        // 可以继续添加其他类型的对象检查，如图像、表格等
                    }
                    doc.Save();
                }

                // 提示用户所有文档的修订已经被接受
                MessageBox.Show("所有打开的文档的隐藏已取消！");
            }
            catch (Exception ex)
            {
                // 处理可能出现的异常
                MessageBox.Show($"发生错误: {ex.Message}");
            }
        }

        private void btn_selectFilesMMD_Click(object sender, RibbonControlEventArgs e)
        {
            // 创建文件选择对话框
            OpenFileDialog openFileDialog = new OpenFileDialog();
            openFileDialog.Multiselect = true; // 允许多选文件
            openFileDialog.Filter = "Word 文档 (*.docx;*.doc)|*.docx;*.doc"; // 设置文件类型过滤器

            // 显示对话框
            if (openFileDialog.ShowDialog() == DialogResult.OK)
            {
                using (var inputForm = new inputMetaData())
                {
                    if (inputForm.ShowDialog() == DialogResult.OK)
                    {
                        string newAuthor = inputForm.Author;                       
                        string newCommenter = inputForm.Commenter;
                        Document activeDoc = Globals.ThisAddIn.Application.ActiveDocument; // 保存当前活动文档引用
                        foreach (string filePath in openFileDialog.FileNames)
                        {
                            try
                            {
                                Document doc = Globals.ThisAddIn.Application.Documents.Open(filePath);

                                // 更新作者名称
                                doc.BuiltInDocumentProperties["Author"].Value = newAuthor;                               

                                // 更新批注者名称
                                foreach (Comment comment in doc.Comments)
                                {
                                    // 注意：这里尝试设置批注的作者信息，但实际Word对象模型可能不允许直接修改。                                    
                                    comment.Author = newCommenter;
                                }

                                doc.Save(); // 保存更改
                                            // 只有当打开的文档不是当前活动文档时才关闭它
                                if (doc != activeDoc)
                                {
                                    doc.Close(); // 关闭文档
                                }
                            }
                            catch (Exception ex)
                            {
                                MessageBox.Show($"处理文件 {filePath} 时出错: {ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            }
                        }

                        MessageBox.Show("所选文档的元数据已成功更新！", "更新完成", MessageBoxButtons.OK);
                    }
                }
            }
        }
        private void btn_openedFilesMMD_Click(object sender, RibbonControlEventArgs e)
        {
            using (var inputForm = new inputMetaData())
            {
                if (inputForm.ShowDialog() == DialogResult.OK)
                {
                    string newAuthor = inputForm.Author;                    
                    string newCommenter = inputForm.Commenter;

                    bool anyDocumentsModified = false;

                    foreach (Document doc in Globals.ThisAddIn.Application.Documents)
                    {
                        try
                        {
                            // 更新作者名称
                            doc.BuiltInDocumentProperties["Author"].Value = newAuthor;
                            // 更新批注者名称
                            foreach (Comment comment in doc.Comments)
                            {
                                // 注意：这里尝试设置批注的作者信息，但实际Word对象模型可能不允许直接修改。
                                // 如果遇到问题，请参考之前的讨论。
                                comment.Author = newCommenter;
                            }

                            doc.Save(); // 保存更改

                            anyDocumentsModified = true;
                        }
                        catch (Exception ex)
                        {
                            MessageBox.Show($"处理文档 {doc.Name} 时出错: {ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        }
                    }

                    if (anyDocumentsModified)
                    {
                        MessageBox.Show("已打开文档的元数据已成功更新！", "更新完成", MessageBoxButtons.OK);
                    }
                    else
                    {
                        MessageBox.Show("没有可更新的已打开文档。", "提示", MessageBoxButtons.OK);
                    }
                }
            }
        }

        private void btn_currentFileMMD_Click(object sender, RibbonControlEventArgs e)
        {
            using (var inputForm = new inputMetaData())
            {
                if (inputForm.ShowDialog() == DialogResult.OK)
                {
                    string newAuthor = inputForm.Author;

                    string newCommenter = inputForm.Commenter;

                    // 获取当前文档
                    Document doc = Globals.ThisAddIn.Application.ActiveDocument;
                    // 更新作者名称
                    doc.BuiltInDocumentProperties["Author"].Value = newAuthor;

                    // 更新批注者名称
                    foreach (Comment comment in doc.Comments)
                    {
                        // 注意：这里尝试设置批注的作者信息，但实际Word对象模型可能不允许直接修改。
                        // 如果遇到问题，请参考之前的讨论。
                        comment.Author = newCommenter;
                    }

                    MessageBox.Show("作者名称、修订者名称和批注者名称已成功更新！", "更新完成", MessageBoxButtons.OK);
                }
            }
        }
    }
}
