namespace MFPCAutoRig
{
    partial class FormMain
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        /// Clean up any resources being used.
        /// </summary>
        /// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Windows Form Designer generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            this.components = new System.ComponentModel.Container();
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FormMain));
            this.timerMenu_Tick = new System.Windows.Forms.Timer(this.components);
            this.timerMenuBack_Tick = new System.Windows.Forms.Timer(this.components);
            this.Mainpanel = new System.Windows.Forms.Panel();
            this.dBCToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
            this.lDFToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
            this.networkComparatorToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
            this.diagAutomationToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
            this.generateCAPLToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
            this.generateScriptToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
            this.layoutToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
            this.contextMenuStrip1 = new System.Windows.Forms.ContextMenuStrip(this.components);
            this.contextMenuStrip2 = new System.Windows.Forms.ContextMenuStrip(this.components);
            this.contextMenuStrip3 = new System.Windows.Forms.ContextMenuStrip(this.components);
            this.leftGradientPanel = new MFPCAutoRig.GradientPanel();
            this.btnE2EValidator = new MFPCAutoRig.CustomButton();
            this.customButton1 = new MFPCAutoRig.CustomButton();
            this.btnDiagAutomation = new MFPCAutoRig.CustomButton();
            this.btnNetworkComparator = new MFPCAutoRig.CustomButton();
            this.topGradientPanel = new MFPCAutoRig.GradientPanel();
            this.label1 = new System.Windows.Forms.Label();
            this.btnHome = new MFPCAutoRig.CustomButton();
            this.pictureBox1 = new System.Windows.Forms.PictureBox();
            this.menuStrip1 = new System.Windows.Forms.MenuStrip();
            this.helpToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
            this.networkComparatorToolStripMenuItem1 = new System.Windows.Forms.ToolStripMenuItem();
            this.diagAutomationToolStripMenuItem1 = new System.Windows.Forms.ToolStripMenuItem();
            this.leftGradientPanel.SuspendLayout();
            this.topGradientPanel.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.pictureBox1)).BeginInit();
            this.menuStrip1.SuspendLayout();
            this.SuspendLayout();
            // 
            // timerMenu_Tick
            // 
            this.timerMenu_Tick.Interval = 1;
            this.timerMenu_Tick.Tick += new System.EventHandler(this.timerMenu_Tick_Tick);
            // 
            // timerMenuBack_Tick
            // 
            this.timerMenuBack_Tick.Interval = 1;
            this.timerMenuBack_Tick.Tick += new System.EventHandler(this.timerMenuBack_Tick_Tick);
            // 
            // Mainpanel
            // 
            this.Mainpanel.Dock = System.Windows.Forms.DockStyle.Fill;
            this.Mainpanel.Location = new System.Drawing.Point(291, 103);
            this.Mainpanel.Name = "Mainpanel";
            this.Mainpanel.Size = new System.Drawing.Size(877, 537);
            this.Mainpanel.TabIndex = 2;
            this.Mainpanel.Paint += new System.Windows.Forms.PaintEventHandler(this.Mainpanel_Paint);
            // 
            // dBCToolStripMenuItem
            // 
            this.dBCToolStripMenuItem.Name = "dBCToolStripMenuItem";
            this.dBCToolStripMenuItem.Size = new System.Drawing.Size(224, 26);
            this.dBCToolStripMenuItem.Text = "DBC";
            // 
            // lDFToolStripMenuItem
            // 
            this.lDFToolStripMenuItem.Name = "lDFToolStripMenuItem";
            this.lDFToolStripMenuItem.Size = new System.Drawing.Size(224, 26);
            this.lDFToolStripMenuItem.Text = "LDF";
            // 
            // networkComparatorToolStripMenuItem
            // 
            this.networkComparatorToolStripMenuItem.Name = "networkComparatorToolStripMenuItem";
            this.networkComparatorToolStripMenuItem.Size = new System.Drawing.Size(224, 26);
            // 
            // diagAutomationToolStripMenuItem
            // 
            this.diagAutomationToolStripMenuItem.DropDownItems.AddRange(new System.Windows.Forms.ToolStripItem[] {
            this.generateCAPLToolStripMenuItem,
            this.generateScriptToolStripMenuItem});
            this.diagAutomationToolStripMenuItem.Name = "diagAutomationToolStripMenuItem";
            this.diagAutomationToolStripMenuItem.Size = new System.Drawing.Size(224, 26);
            this.diagAutomationToolStripMenuItem.Text = "Diag Automation";
            // 
            // generateCAPLToolStripMenuItem
            // 
            this.generateCAPLToolStripMenuItem.Name = "generateCAPLToolStripMenuItem";
            this.generateCAPLToolStripMenuItem.Size = new System.Drawing.Size(190, 26);
            this.generateCAPLToolStripMenuItem.Text = "GenerateCAPL";
            // 
            // generateScriptToolStripMenuItem
            // 
            this.generateScriptToolStripMenuItem.Name = "generateScriptToolStripMenuItem";
            this.generateScriptToolStripMenuItem.Size = new System.Drawing.Size(190, 26);
            this.generateScriptToolStripMenuItem.Text = "GenerateScript";
            // 
            // layoutToolStripMenuItem
            // 
            this.layoutToolStripMenuItem.Name = "layoutToolStripMenuItem";
            this.layoutToolStripMenuItem.Size = new System.Drawing.Size(224, 26);
            this.layoutToolStripMenuItem.Text = "Layout Automation";
            // 
            // contextMenuStrip1
            // 
            this.contextMenuStrip1.ImageScalingSize = new System.Drawing.Size(20, 20);
            this.contextMenuStrip1.Name = "contextMenuStrip1";
            this.contextMenuStrip1.Size = new System.Drawing.Size(61, 4);
            // 
            // contextMenuStrip2
            // 
            this.contextMenuStrip2.ImageScalingSize = new System.Drawing.Size(20, 20);
            this.contextMenuStrip2.Name = "contextMenuStrip2";
            this.contextMenuStrip2.Size = new System.Drawing.Size(61, 4);
            // 
            // contextMenuStrip3
            // 
            this.contextMenuStrip3.ImageScalingSize = new System.Drawing.Size(20, 20);
            this.contextMenuStrip3.Name = "contextMenuStrip3";
            this.contextMenuStrip3.Size = new System.Drawing.Size(61, 4);
            // 
            // leftGradientPanel
            // 
            this.leftGradientPanel.Controls.Add(this.btnE2EValidator);
            this.leftGradientPanel.Controls.Add(this.customButton1);
            this.leftGradientPanel.Controls.Add(this.btnDiagAutomation);
            this.leftGradientPanel.Controls.Add(this.btnNetworkComparator);
            this.leftGradientPanel.Dock = System.Windows.Forms.DockStyle.Left;
            this.leftGradientPanel.gradientEnd = System.Drawing.Color.White;
            this.leftGradientPanel.gradientMiddle = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(240)))), ((int)(((byte)(255)))));
            this.leftGradientPanel.gradientOrientation = MFPCAutoRig.GradientOrientation.Vertical;
            this.leftGradientPanel.gradientStart = System.Drawing.Color.FromArgb(((int)(((byte)(67)))), ((int)(((byte)(120)))), ((int)(((byte)(219)))));
            this.leftGradientPanel.Location = new System.Drawing.Point(0, 103);
            this.leftGradientPanel.Margin = new System.Windows.Forms.Padding(0);
            this.leftGradientPanel.Name = "leftGradientPanel";
            this.leftGradientPanel.Size = new System.Drawing.Size(291, 537);
            this.leftGradientPanel.TabIndex = 1;
            this.leftGradientPanel.Paint += new System.Windows.Forms.PaintEventHandler(this.leftGradientPanel_Paint);
            // 
            // btnE2EValidator
            // 
            this.btnE2EValidator.BackColor = System.Drawing.Color.Transparent;
            this.btnE2EValidator.Dock = System.Windows.Forms.DockStyle.Top;
            this.btnE2EValidator.FlatAppearance.BorderSize = 0;
            this.btnE2EValidator.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnE2EValidator.Font = new System.Drawing.Font("Trebuchet MS", 15F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnE2EValidator.Image = global::MFPCAutoRig.Properties.Resources.Diag_Auto;
            this.btnE2EValidator.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.btnE2EValidator.Location = new System.Drawing.Point(0, 112);
            this.btnE2EValidator.Name = "btnE2EValidator";
            this.btnE2EValidator.Padding = new System.Windows.Forms.Padding(8, 0, 0, 0);
            this.btnE2EValidator.Size = new System.Drawing.Size(291, 56);
            this.btnE2EValidator.TabIndex = 5;
            this.btnE2EValidator.Text = "E2E Validator";
            this.btnE2EValidator.TextImageRelation = System.Windows.Forms.TextImageRelation.ImageBeforeText;
            this.btnE2EValidator.UseVisualStyleBackColor = false;
            this.btnE2EValidator.Click += new System.EventHandler(this.btnE2EValidator_Click);
            // 
            // customButton1
            // 
            this.customButton1.BackColor = System.Drawing.Color.Transparent;
            this.customButton1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Zoom;
            this.customButton1.FlatAppearance.BorderSize = 0;
            this.customButton1.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.customButton1.Image = global::MFPCAutoRig.Properties.Resources.arrow_back;
            this.customButton1.Location = new System.Drawing.Point(257, 326);
            this.customButton1.Name = "customButton1";
            this.customButton1.Size = new System.Drawing.Size(31, 30);
            this.customButton1.TabIndex = 0;
            this.customButton1.UseVisualStyleBackColor = false;
            this.customButton1.Click += new System.EventHandler(this.customButton1_Click);
            // 
            // btnDiagAutomation
            // 
            this.btnDiagAutomation.BackColor = System.Drawing.Color.Transparent;
            this.btnDiagAutomation.Dock = System.Windows.Forms.DockStyle.Top;
            this.btnDiagAutomation.FlatAppearance.BorderSize = 0;
            this.btnDiagAutomation.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnDiagAutomation.Font = new System.Drawing.Font("Trebuchet MS", 15F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnDiagAutomation.Image = global::MFPCAutoRig.Properties.Resources.Diag_Auto;
            this.btnDiagAutomation.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.btnDiagAutomation.Location = new System.Drawing.Point(0, 56);
            this.btnDiagAutomation.Name = "btnDiagAutomation";
            this.btnDiagAutomation.Padding = new System.Windows.Forms.Padding(8, 0, 0, 0);
            this.btnDiagAutomation.Size = new System.Drawing.Size(291, 56);
            this.btnDiagAutomation.TabIndex = 4;
            this.btnDiagAutomation.Text = "DiagAutomation";
            this.btnDiagAutomation.TextImageRelation = System.Windows.Forms.TextImageRelation.ImageBeforeText;
            this.btnDiagAutomation.UseVisualStyleBackColor = false;
            this.btnDiagAutomation.Click += new System.EventHandler(this.btnDiagAutomation_Click);
            // 
            // btnNetworkComparator
            // 
            this.btnNetworkComparator.BackColor = System.Drawing.Color.Transparent;
            this.btnNetworkComparator.Dock = System.Windows.Forms.DockStyle.Top;
            this.btnNetworkComparator.FlatAppearance.BorderSize = 0;
            this.btnNetworkComparator.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnNetworkComparator.Font = new System.Drawing.Font("Trebuchet MS", 15F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnNetworkComparator.Image = global::MFPCAutoRig.Properties.Resources.ChatGPT;
            this.btnNetworkComparator.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.btnNetworkComparator.Location = new System.Drawing.Point(0, 0);
            this.btnNetworkComparator.Name = "btnNetworkComparator";
            this.btnNetworkComparator.Padding = new System.Windows.Forms.Padding(8, 0, 0, 0);
            this.btnNetworkComparator.Size = new System.Drawing.Size(291, 56);
            this.btnNetworkComparator.TabIndex = 3;
            this.btnNetworkComparator.Text = "NetwokComparator";
            this.btnNetworkComparator.TextImageRelation = System.Windows.Forms.TextImageRelation.ImageBeforeText;
            this.btnNetworkComparator.UseVisualStyleBackColor = false;
            this.btnNetworkComparator.Click += new System.EventHandler(this.btnNetworkComparator_Click);
            // 
            // topGradientPanel
            // 
            this.topGradientPanel.CausesValidation = false;
            this.topGradientPanel.Controls.Add(this.label1);
            this.topGradientPanel.Controls.Add(this.btnHome);
            this.topGradientPanel.Controls.Add(this.pictureBox1);
            this.topGradientPanel.Controls.Add(this.menuStrip1);
            this.topGradientPanel.Cursor = System.Windows.Forms.Cursors.Default;
            this.topGradientPanel.Dock = System.Windows.Forms.DockStyle.Top;
            this.topGradientPanel.gradientEnd = System.Drawing.Color.White;
            this.topGradientPanel.gradientMiddle = System.Drawing.Color.White;
            this.topGradientPanel.gradientOrientation = MFPCAutoRig.GradientOrientation.Horizontal;
            this.topGradientPanel.gradientStart = System.Drawing.Color.FromArgb(((int)(((byte)(67)))), ((int)(((byte)(120)))), ((int)(((byte)(219)))));
            this.topGradientPanel.Location = new System.Drawing.Point(0, 0);
            this.topGradientPanel.Margin = new System.Windows.Forms.Padding(0);
            this.topGradientPanel.Name = "topGradientPanel";
            this.topGradientPanel.Size = new System.Drawing.Size(1168, 103);
            this.topGradientPanel.TabIndex = 0;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.Color.Transparent;
            this.label1.Font = new System.Drawing.Font("Trebuchet MS", 19.8F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(511, 37);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(362, 42);
            this.label1.TabIndex = 3;
            this.label1.Text = "MPFC Automation Tool";
            this.label1.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
            // 
            // btnHome
            // 
            this.btnHome.BackColor = System.Drawing.Color.Transparent;
            this.btnHome.BackgroundImage = global::MFPCAutoRig.Properties.Resources.home_100dp_43AADB;
            this.btnHome.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.btnHome.FlatAppearance.BorderSize = 0;
            this.btnHome.FlatAppearance.MouseOverBackColor = System.Drawing.Color.FromArgb(((int)(((byte)(67)))), ((int)(((byte)(120)))), ((int)(((byte)(219)))));
            this.btnHome.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnHome.Location = new System.Drawing.Point(12, 37);
            this.btnHome.Name = "btnHome";
            this.btnHome.Size = new System.Drawing.Size(72, 63);
            this.btnHome.TabIndex = 0;
            this.btnHome.UseVisualStyleBackColor = false;
            this.btnHome.Click += new System.EventHandler(this.btnHome_Click);
            // 
            // pictureBox1
            // 
            this.pictureBox1.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Right)));
            this.pictureBox1.BackColor = System.Drawing.SystemColors.Control;
            this.pictureBox1.Image = global::MFPCAutoRig.Properties.Resources.image;
            this.pictureBox1.Location = new System.Drawing.Point(894, 15);
            this.pictureBox1.Name = "pictureBox1";
            this.pictureBox1.Size = new System.Drawing.Size(262, 79);
            this.pictureBox1.SizeMode = System.Windows.Forms.PictureBoxSizeMode.StretchImage;
            this.pictureBox1.TabIndex = 0;
            this.pictureBox1.TabStop = false;
            // 
            // menuStrip1
            // 
            this.menuStrip1.BackColor = System.Drawing.Color.Transparent;
            this.menuStrip1.Dock = System.Windows.Forms.DockStyle.None;
            this.menuStrip1.ImageScalingSize = new System.Drawing.Size(20, 20);
            this.menuStrip1.Items.AddRange(new System.Windows.Forms.ToolStripItem[] {
            this.helpToolStripMenuItem});
            this.menuStrip1.Location = new System.Drawing.Point(99, 66);
            this.menuStrip1.Name = "menuStrip1";
            this.menuStrip1.Size = new System.Drawing.Size(86, 37);
            this.menuStrip1.TabIndex = 5;
            this.menuStrip1.Text = "menuStrip1";
            // 
            // helpToolStripMenuItem
            // 
            this.helpToolStripMenuItem.BackColor = System.Drawing.Color.Transparent;
            this.helpToolStripMenuItem.DropDownItems.AddRange(new System.Windows.Forms.ToolStripItem[] {
            this.networkComparatorToolStripMenuItem1,
            this.diagAutomationToolStripMenuItem1});
            this.helpToolStripMenuItem.Font = new System.Drawing.Font("Trebuchet MS", 14F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.helpToolStripMenuItem.Name = "helpToolStripMenuItem";
            this.helpToolStripMenuItem.ShortcutKeys = ((System.Windows.Forms.Keys)((System.Windows.Forms.Keys.Control | System.Windows.Forms.Keys.F1)));
            this.helpToolStripMenuItem.Size = new System.Drawing.Size(78, 33);
            this.helpToolStripMenuItem.Text = "Help";
            this.helpToolStripMenuItem.Click += new System.EventHandler(this.helpToolStripMenuItem_Click);
            // 
            // networkComparatorToolStripMenuItem1
            // 
            this.networkComparatorToolStripMenuItem1.BackColor = System.Drawing.SystemColors.Control;
            this.networkComparatorToolStripMenuItem1.Font = new System.Drawing.Font("Trebuchet MS", 12F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.networkComparatorToolStripMenuItem1.Name = "networkComparatorToolStripMenuItem1";
            this.networkComparatorToolStripMenuItem1.Size = new System.Drawing.Size(295, 30);
            this.networkComparatorToolStripMenuItem1.Text = "Network Comparator";
            this.networkComparatorToolStripMenuItem1.Click += new System.EventHandler(this.networkComparatorToolStripMenuItem1_Click);
            // 
            // diagAutomationToolStripMenuItem1
            // 
            this.diagAutomationToolStripMenuItem1.Font = new System.Drawing.Font("Trebuchet MS", 12F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.diagAutomationToolStripMenuItem1.Name = "diagAutomationToolStripMenuItem1";
            this.diagAutomationToolStripMenuItem1.Size = new System.Drawing.Size(295, 30);
            this.diagAutomationToolStripMenuItem1.Text = "Diag Automation";
            this.diagAutomationToolStripMenuItem1.Click += new System.EventHandler(this.diagAutomationToolStripMenuItem1_Click);
            // 
            // FormMain
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink;
            this.ClientSize = new System.Drawing.Size(1168, 640);
            this.Controls.Add(this.Mainpanel);
            this.Controls.Add(this.leftGradientPanel);
            this.Controls.Add(this.topGradientPanel);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Name = "FormMain";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.WindowState = System.Windows.Forms.FormWindowState.Maximized;
            this.Load += new System.EventHandler(this.FormMain_Load);
            this.leftGradientPanel.ResumeLayout(false);
            this.topGradientPanel.ResumeLayout(false);
            this.topGradientPanel.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.pictureBox1)).EndInit();
            this.menuStrip1.ResumeLayout(false);
            this.menuStrip1.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private GradientPanel topGradientPanel;
        private System.Windows.Forms.PictureBox pictureBox1;
        private GradientPanel leftGradientPanel;
        private CustomButton btnHome;
        private CustomButton btnDiagAutomation;
        private CustomButton btnNetworkComparator;
        private CustomButton customButton1;
        private System.Windows.Forms.Timer timerMenu_Tick;
        private System.Windows.Forms.Timer timerMenuBack_Tick;
        private System.Windows.Forms.Panel Mainpanel;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.ToolStripMenuItem networkComparatorToolStripMenuItem;
        private System.Windows.Forms.ToolStripMenuItem dBCToolStripMenuItem;
        private System.Windows.Forms.ToolStripMenuItem lDFToolStripMenuItem;
        private System.Windows.Forms.ToolStripMenuItem diagAutomationToolStripMenuItem;
        private System.Windows.Forms.ToolStripMenuItem generateCAPLToolStripMenuItem;
        private System.Windows.Forms.ToolStripMenuItem generateScriptToolStripMenuItem;
        private System.Windows.Forms.ToolStripMenuItem layoutToolStripMenuItem;
        private System.Windows.Forms.ContextMenuStrip contextMenuStrip1;
        private System.Windows.Forms.ContextMenuStrip contextMenuStrip2;
        private System.Windows.Forms.ContextMenuStrip contextMenuStrip3;
        private System.Windows.Forms.MenuStrip menuStrip1;
        private System.Windows.Forms.ToolStripMenuItem helpToolStripMenuItem;
        private System.Windows.Forms.ToolStripMenuItem networkComparatorToolStripMenuItem1;
        private System.Windows.Forms.ToolStripMenuItem diagAutomationToolStripMenuItem1;
        private CustomButton btnE2EValidator;
    }
}

