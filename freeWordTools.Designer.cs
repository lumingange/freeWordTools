namespace freeTools
{
    partial class freeWordTools : Microsoft.Office.Tools.Ribbon.RibbonBase
    {
        /// <summary>
        /// 必需的设计器变量。
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        public freeWordTools()
            : base(Globals.Factory.GetRibbonFactory())
        {
            InitializeComponent();
        }

        /// <summary> 
        /// 清理所有正在使用的资源。
        /// </summary>
        /// <param name="disposing">如果应释放托管资源，为 true；否则为 false。</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region 组件设计器生成的代码

        /// <summary>
        /// 设计器支持所需的方法 - 不要修改
        /// 使用代码编辑器修改此方法的内容。
        /// </summary>
        private void InitializeComponent()
        {
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(freeWordTools));
            this.tab1 = this.Factory.CreateRibbonTab();
            this.AAR = this.Factory.CreateRibbonGroup();
            this.btn_selectFilesAAR = this.Factory.CreateRibbonButton();
            this.btn_openedFilesAAR = this.Factory.CreateRibbonButton();
            this.btn_currentFileAAR = this.Factory.CreateRibbonButton();
            this.NTT = this.Factory.CreateRibbonGroup();
            this.btn_selectFilesNTT = this.Factory.CreateRibbonButton();
            this.btn_openFilesNTT = this.Factory.CreateRibbonButton();
            this.btn_currentFileNTT = this.Factory.CreateRibbonButton();
            this.group2 = this.Factory.CreateRibbonGroup();
            this.btn_selectFilesUHC = this.Factory.CreateRibbonButton();
            this.btn_openedFilesUHC = this.Factory.CreateRibbonButton();
            this.btn_currentFileUHC = this.Factory.CreateRibbonButton();
            this.gp_ModifyMetaData = this.Factory.CreateRibbonGroup();
            this.btn_selectFilesMMD = this.Factory.CreateRibbonButton();
            this.btn_openedFilesMMD = this.Factory.CreateRibbonButton();
            this.btn_currentFileMMD = this.Factory.CreateRibbonButton();
            this.tab1.SuspendLayout();
            this.AAR.SuspendLayout();
            this.NTT.SuspendLayout();
            this.group2.SuspendLayout();
            this.gp_ModifyMetaData.SuspendLayout();
            this.SuspendLayout();
            // 
            // tab1
            // 
            this.tab1.Groups.Add(this.AAR);
            this.tab1.Groups.Add(this.NTT);
            this.tab1.Groups.Add(this.group2);
            this.tab1.Groups.Add(this.gp_ModifyMetaData);
            this.tab1.Label = "freeWordTools";
            this.tab1.Name = "tab1";
            this.tab1.Position = this.Factory.RibbonPosition.AfterOfficeId("TabHome");
            // 
            // AAR
            // 
            this.AAR.Items.Add(this.btn_selectFilesAAR);
            this.AAR.Items.Add(this.btn_openedFilesAAR);
            this.AAR.Items.Add(this.btn_currentFileAAR);
            this.AAR.Label = "AcceptAllRevisions";
            this.AAR.Name = "AAR";
            // 
            // btn_selectFilesAAR
            // 
            this.btn_selectFilesAAR.Image = ((System.Drawing.Image)(resources.GetObject("btn_selectFilesAAR.Image")));
            this.btn_selectFilesAAR.Label = "selectFilesAAR";
            this.btn_selectFilesAAR.Name = "btn_selectFilesAAR";
            this.btn_selectFilesAAR.ShowImage = true;
            this.btn_selectFilesAAR.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btn_selectFilesAAR_Click);
            // 
            // btn_openedFilesAAR
            // 
            this.btn_openedFilesAAR.Image = ((System.Drawing.Image)(resources.GetObject("btn_openedFilesAAR.Image")));
            this.btn_openedFilesAAR.Label = "openedFilesAAR";
            this.btn_openedFilesAAR.Name = "btn_openedFilesAAR";
            this.btn_openedFilesAAR.ShowImage = true;
            this.btn_openedFilesAAR.Tag = "";
            this.btn_openedFilesAAR.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btn_openedFilesAAR_Click);
            // 
            // btn_currentFileAAR
            // 
            this.btn_currentFileAAR.Image = ((System.Drawing.Image)(resources.GetObject("btn_currentFileAAR.Image")));
            this.btn_currentFileAAR.Label = "currentFileAAR";
            this.btn_currentFileAAR.Name = "btn_currentFileAAR";
            this.btn_currentFileAAR.ShowImage = true;
            this.btn_currentFileAAR.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btn_currentFileAAR_Click);
            // 
            // NTT
            // 
            this.NTT.Items.Add(this.btn_selectFilesNTT);
            this.NTT.Items.Add(this.btn_openFilesNTT);
            this.NTT.Items.Add(this.btn_currentFileNTT);
            this.NTT.Label = "NumbersToText";
            this.NTT.Name = "NTT";
            // 
            // btn_selectFilesNTT
            // 
            this.btn_selectFilesNTT.Image = ((System.Drawing.Image)(resources.GetObject("btn_selectFilesNTT.Image")));
            this.btn_selectFilesNTT.Label = "selectFilesNTT";
            this.btn_selectFilesNTT.Name = "btn_selectFilesNTT";
            this.btn_selectFilesNTT.ShowImage = true;
            this.btn_selectFilesNTT.SuperTip = "选中文档并去除自动编号，并保留文本。";
            this.btn_selectFilesNTT.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btn_selectFilesNTT_Click);
            // 
            // btn_openFilesNTT
            // 
            this.btn_openFilesNTT.Image = ((System.Drawing.Image)(resources.GetObject("btn_openFilesNTT.Image")));
            this.btn_openFilesNTT.Label = "openedFilesNTT";
            this.btn_openFilesNTT.Name = "btn_openFilesNTT";
            this.btn_openFilesNTT.ShowImage = true;
            this.btn_openFilesNTT.SuperTip = "所有已打开的文档去除自动编号，并保留文本。";
            this.btn_openFilesNTT.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btn_openFilesNTT_Click);
            // 
            // btn_currentFileNTT
            // 
            this.btn_currentFileNTT.Image = ((System.Drawing.Image)(resources.GetObject("btn_currentFileNTT.Image")));
            this.btn_currentFileNTT.Label = "currentFileNTT";
            this.btn_currentFileNTT.Name = "btn_currentFileNTT";
            this.btn_currentFileNTT.ShowImage = true;
            this.btn_currentFileNTT.SuperTip = "当前文档去除自动编号，并保留文本。";
            this.btn_currentFileNTT.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btn_currentFileNTT_Click);
            // 
            // group2
            // 
            this.group2.Items.Add(this.btn_selectFilesUHC);
            this.group2.Items.Add(this.btn_openedFilesUHC);
            this.group2.Items.Add(this.btn_currentFileUHC);
            this.group2.Label = "UnhideContent";
            this.group2.Name = "group2";
            // 
            // btn_selectFilesUHC
            // 
            this.btn_selectFilesUHC.Image = ((System.Drawing.Image)(resources.GetObject("btn_selectFilesUHC.Image")));
            this.btn_selectFilesUHC.Label = "selectFilesUHC";
            this.btn_selectFilesUHC.Name = "btn_selectFilesUHC";
            this.btn_selectFilesUHC.ShowImage = true;
            this.btn_selectFilesUHC.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btn_selectFilesUHC_Click);
            // 
            // btn_openedFilesUHC
            // 
            this.btn_openedFilesUHC.Image = ((System.Drawing.Image)(resources.GetObject("btn_openedFilesUHC.Image")));
            this.btn_openedFilesUHC.Label = "openedFilesUHC";
            this.btn_openedFilesUHC.Name = "btn_openedFilesUHC";
            this.btn_openedFilesUHC.ShowImage = true;
            this.btn_openedFilesUHC.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btn_openedFilesUHC_Click);
            // 
            // btn_currentFileUHC
            // 
            this.btn_currentFileUHC.Image = ((System.Drawing.Image)(resources.GetObject("btn_currentFileUHC.Image")));
            this.btn_currentFileUHC.Label = "currentFileUHC";
            this.btn_currentFileUHC.Name = "btn_currentFileUHC";
            this.btn_currentFileUHC.ShowImage = true;
            this.btn_currentFileUHC.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btn_currentFileUHC_Click);
            // 
            // gp_ModifyMetaData
            // 
            this.gp_ModifyMetaData.Items.Add(this.btn_selectFilesMMD);
            this.gp_ModifyMetaData.Items.Add(this.btn_openedFilesMMD);
            this.gp_ModifyMetaData.Items.Add(this.btn_currentFileMMD);
            this.gp_ModifyMetaData.Label = "ModifyMetaData";
            this.gp_ModifyMetaData.Name = "gp_ModifyMetaData";
            // 
            // btn_selectFilesMMD
            // 
            this.btn_selectFilesMMD.Label = "selectFilesMMD";
            this.btn_selectFilesMMD.Name = "btn_selectFilesMMD";
            this.btn_selectFilesMMD.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btn_selectFilesMMD_Click);
            // 
            // btn_openedFilesMMD
            // 
            this.btn_openedFilesMMD.Label = "openedFilesMMD";
            this.btn_openedFilesMMD.Name = "btn_openedFilesMMD";
            this.btn_openedFilesMMD.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btn_openedFilesMMD_Click);
            // 
            // btn_currentFileMMD
            // 
            this.btn_currentFileMMD.Label = "currentFileMMD";
            this.btn_currentFileMMD.Name = "btn_currentFileMMD";
            this.btn_currentFileMMD.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btn_currentFileMMD_Click);
            // 
            // freeWordTools
            // 
            this.Name = "freeWordTools";
            this.RibbonType = "Microsoft.Word.Document";
            this.Tabs.Add(this.tab1);
            this.Load += new Microsoft.Office.Tools.Ribbon.RibbonUIEventHandler(this.freeWordTools_Load);
            this.tab1.ResumeLayout(false);
            this.tab1.PerformLayout();
            this.AAR.ResumeLayout(false);
            this.AAR.PerformLayout();
            this.NTT.ResumeLayout(false);
            this.NTT.PerformLayout();
            this.group2.ResumeLayout(false);
            this.group2.PerformLayout();
            this.gp_ModifyMetaData.ResumeLayout(false);
            this.gp_ModifyMetaData.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        internal Microsoft.Office.Tools.Ribbon.RibbonTab tab1;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup AAR;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btn_openedFilesAAR;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btn_selectFilesAAR;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btn_currentFileAAR;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup NTT;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btn_selectFilesNTT;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btn_openFilesNTT;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btn_currentFileNTT;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup group2;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btn_selectFilesUHC;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btn_openedFilesUHC;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btn_currentFileUHC;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup gp_ModifyMetaData;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btn_selectFilesMMD;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btn_openedFilesMMD;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btn_currentFileMMD;
    }

    partial class ThisRibbonCollection
    {
        internal freeWordTools freeTools
        {
            get { return this.GetRibbon<freeWordTools>(); }
        }
    }
}
