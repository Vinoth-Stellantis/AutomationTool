namespace MFPCAutoRig.Forms
{
    partial class NetworkComparatorForm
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
            this.NCPanel = new System.Windows.Forms.Panel();
            this.textBoxOld = new System.Windows.Forms.TextBox();
            this.textBoxNew = new System.Windows.Forms.TextBox();
            this.btnNewFile = new System.Windows.Forms.Button();
            this.btnOldFile = new System.Windows.Forms.Button();
            this.btnDBC = new System.Windows.Forms.RadioButton();
            this.btnLDF = new System.Windows.Forms.RadioButton();
            this.btnProcessFiles = new System.Windows.Forms.Button();
            this.OldFileLabel = new MFPCAutoRig.CustomLabel();
            this.NewFileLabel = new MFPCAutoRig.CustomLabel();
            this.NCPanel.SuspendLayout();
            this.SuspendLayout();
            // 
            // NCPanel
            // 
            this.NCPanel.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(195)))), ((int)(((byte)(223)))), ((int)(((byte)(254)))));
            this.NCPanel.Controls.Add(this.btnProcessFiles);
            this.NCPanel.Controls.Add(this.btnLDF);
            this.NCPanel.Controls.Add(this.btnDBC);
            this.NCPanel.Controls.Add(this.btnNewFile);
            this.NCPanel.Controls.Add(this.btnOldFile);
            this.NCPanel.Controls.Add(this.textBoxNew);
            this.NCPanel.Controls.Add(this.textBoxOld);
            this.NCPanel.Controls.Add(this.OldFileLabel);
            this.NCPanel.Controls.Add(this.NewFileLabel);
            this.NCPanel.Dock = System.Windows.Forms.DockStyle.Fill;
            this.NCPanel.Font = new System.Drawing.Font("Trebuchet MS", 16.8F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.NCPanel.Location = new System.Drawing.Point(0, 0);
            this.NCPanel.Name = "NCPanel";
            this.NCPanel.Size = new System.Drawing.Size(897, 423);
            this.NCPanel.TabIndex = 0;
            this.NCPanel.Paint += new System.Windows.Forms.PaintEventHandler(this.NCPanel_Paint);
            // 
            // textBoxOld
            // 
            this.textBoxOld.Anchor = System.Windows.Forms.AnchorStyles.None;
            this.textBoxOld.Font = new System.Drawing.Font("Microsoft Sans Serif", 17F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.textBoxOld.Location = new System.Drawing.Point(322, 116);
            this.textBoxOld.Name = "textBoxOld";
            this.textBoxOld.Size = new System.Drawing.Size(418, 40);
            this.textBoxOld.TabIndex = 4;
            // 
            // textBoxNew
            // 
            this.textBoxNew.Anchor = System.Windows.Forms.AnchorStyles.None;
            this.textBoxNew.Font = new System.Drawing.Font("Microsoft Sans Serif", 17F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.textBoxNew.Location = new System.Drawing.Point(322, 205);
            this.textBoxNew.Name = "textBoxNew";
            this.textBoxNew.Size = new System.Drawing.Size(418, 40);
            this.textBoxNew.TabIndex = 5;
            // 
            // btnNewFile
            // 
            this.btnNewFile.Anchor = System.Windows.Forms.AnchorStyles.None;
            this.btnNewFile.BackgroundImage = global::MFPCAutoRig.Properties.Resources.dbc;
            this.btnNewFile.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Zoom;
            this.btnNewFile.Location = new System.Drawing.Point(755, 208);
            this.btnNewFile.Name = "btnNewFile";
            this.btnNewFile.Size = new System.Drawing.Size(47, 37);
            this.btnNewFile.TabIndex = 7;
            this.btnNewFile.UseVisualStyleBackColor = true;
            this.btnNewFile.Click += new System.EventHandler(this.btnNewFile_Click);
            // 
            // btnOldFile
            // 
            this.btnOldFile.Anchor = System.Windows.Forms.AnchorStyles.None;
            this.btnOldFile.BackgroundImage = global::MFPCAutoRig.Properties.Resources.dbc;
            this.btnOldFile.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Zoom;
            this.btnOldFile.Location = new System.Drawing.Point(755, 116);
            this.btnOldFile.Name = "btnOldFile";
            this.btnOldFile.Size = new System.Drawing.Size(47, 44);
            this.btnOldFile.TabIndex = 6;
            this.btnOldFile.UseVisualStyleBackColor = true;
            this.btnOldFile.Click += new System.EventHandler(this.btnOldFile_Click);
            // 
            // btnDBC
            // 
            this.btnDBC.Anchor = System.Windows.Forms.AnchorStyles.None;
            this.btnDBC.AutoSize = true;
            this.btnDBC.BackColor = System.Drawing.Color.Transparent;
            this.btnDBC.Font = new System.Drawing.Font("Trebuchet MS", 17F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnDBC.Location = new System.Drawing.Point(353, 36);
            this.btnDBC.Name = "btnDBC";
            this.btnDBC.Size = new System.Drawing.Size(92, 41);
            this.btnDBC.TabIndex = 8;
            this.btnDBC.TabStop = true;
            this.btnDBC.Text = "DBC";
            this.btnDBC.UseVisualStyleBackColor = false;
            this.btnDBC.CheckedChanged += new System.EventHandler(this.btnDBC_CheckedChanged);
            // 
            // btnLDF
            // 
            this.btnLDF.Anchor = System.Windows.Forms.AnchorStyles.None;
            this.btnLDF.AutoSize = true;
            this.btnLDF.BackColor = System.Drawing.Color.Transparent;
            this.btnLDF.Font = new System.Drawing.Font("Trebuchet MS", 17F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnLDF.Location = new System.Drawing.Point(537, 36);
            this.btnLDF.Name = "btnLDF";
            this.btnLDF.Size = new System.Drawing.Size(90, 41);
            this.btnLDF.TabIndex = 9;
            this.btnLDF.TabStop = true;
            this.btnLDF.Text = "LDF";
            this.btnLDF.UseVisualStyleBackColor = false;
            this.btnLDF.CheckedChanged += new System.EventHandler(this.btnLDF_CheckedChanged);
            // 
            // btnProcessFiles
            // 
            this.btnProcessFiles.Anchor = System.Windows.Forms.AnchorStyles.None;
            this.btnProcessFiles.BackColor = System.Drawing.Color.Transparent;
            this.btnProcessFiles.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnProcessFiles.Location = new System.Drawing.Point(437, 294);
            this.btnProcessFiles.Name = "btnProcessFiles";
            this.btnProcessFiles.Size = new System.Drawing.Size(222, 60);
            this.btnProcessFiles.TabIndex = 10;
            this.btnProcessFiles.Text = "Process Dbc";
            this.btnProcessFiles.UseVisualStyleBackColor = false;
            this.btnProcessFiles.Click += new System.EventHandler(this.btnProcessFiles_Click);
            // 
            // OldFileLabel
            // 
            this.OldFileLabel.Anchor = System.Windows.Forms.AnchorStyles.None;
            this.OldFileLabel.AutoSize = true;
            this.OldFileLabel.BackColor = System.Drawing.Color.Transparent;
            this.OldFileLabel.Font = new System.Drawing.Font("Trebuchet MS", 17F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.OldFileLabel.GradientAngle = 90F;
            this.OldFileLabel.GradientBottom = System.Drawing.Color.MediumVioletRed;
            this.OldFileLabel.GradientTop = System.Drawing.Color.DodgerBlue;
            this.OldFileLabel.Location = new System.Drawing.Point(81, 116);
            this.OldFileLabel.Name = "OldFileLabel";
            this.OldFileLabel.Size = new System.Drawing.Size(220, 37);
            this.OldFileLabel.TabIndex = 3;
            this.OldFileLabel.Text = "Select Old DBC";
            // 
            // NewFileLabel
            // 
            this.NewFileLabel.Anchor = System.Windows.Forms.AnchorStyles.None;
            this.NewFileLabel.AutoSize = true;
            this.NewFileLabel.BackColor = System.Drawing.Color.Transparent;
            this.NewFileLabel.Font = new System.Drawing.Font("Trebuchet MS", 17F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.NewFileLabel.GradientAngle = 90F;
            this.NewFileLabel.GradientBottom = System.Drawing.Color.MediumVioletRed;
            this.NewFileLabel.GradientTop = System.Drawing.Color.DodgerBlue;
            this.NewFileLabel.Location = new System.Drawing.Point(68, 208);
            this.NewFileLabel.Name = "NewFileLabel";
            this.NewFileLabel.Size = new System.Drawing.Size(233, 37);
            this.NewFileLabel.TabIndex = 2;
            this.NewFileLabel.Text = "Select New DBC";
            // 
            // NetworkComparatorForm
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 16F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(897, 423);
            this.Controls.Add(this.NCPanel);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.None;
            this.Name = "NetworkComparatorForm";
            this.Text = "NetworkComparatorForm";
            this.NCPanel.ResumeLayout(false);
            this.NCPanel.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Panel NCPanel;
        private CustomLabel OldFileLabel;
        private CustomLabel NewFileLabel;
        private System.Windows.Forms.TextBox textBoxNew;
        private System.Windows.Forms.TextBox textBoxOld;
        private System.Windows.Forms.Button btnNewFile;
        private System.Windows.Forms.Button btnOldFile;
        private System.Windows.Forms.RadioButton btnLDF;
        private System.Windows.Forms.RadioButton btnDBC;
        private System.Windows.Forms.Button btnProcessFiles;
    }
}