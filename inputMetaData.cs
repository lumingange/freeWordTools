using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace freeTools
{
    public partial class inputMetaData : Form
    {
        public inputMetaData()
        {
            InitializeComponent();
        }



        private void InitializeComponents()
        {
            // 如果控件是通过设计器添加的，这部分可以省略
            // 否则需要手动初始化控件并设置其属性
        }

        // 公共属性用于获取用户输入的数据
        public string Author => textBoxAuthor.Text;
       
        public string Commenter => textBoxCommenter.Text;

        // 按钮点击事件处理程序
        private void buttonOk_Click(object sender, EventArgs e)
        {
            this.DialogResult = DialogResult.OK;
            this.Close();
        }

        private void buttonCancel_Click(object sender, EventArgs e)
        {
            this.DialogResult = DialogResult.Cancel;
            this.Close();
        }
    }
}
