namespace MFPCAutoRig.Forms
{
    partial class DiagForm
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
            this.btnGenerateScript = new System.Windows.Forms.RadioButton();
            this.btnExtractDiagSheet = new System.Windows.Forms.RadioButton();
            this.textBoxDiagnostics = new System.Windows.Forms.TextBox();
            this.btnDiagSelectDoc = new System.Windows.Forms.Button();
            this.btnProcess = new System.Windows.Forms.Button();
            this.btnGenerateTestCase = new System.Windows.Forms.RadioButton();
            this.btnReportConversion = new System.Windows.Forms.RadioButton();
            this.DiagLabel = new MFPCAutoRig.CustomLabel();
            this.SuspendLayout();
            // 
            // btnGenerateScript
            // 
            this.btnGenerateScript.Anchor = System.Windows.Forms.AnchorStyles.None;
            this.btnGenerateScript.AutoSize = true;
            this.btnGenerateScript.BackColor = System.Drawing.Color.Transparent;
            this.btnGenerateScript.Font = new System.Drawing.Font("Trebuchet MS", 17F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnGenerateScript.Location = new System.Drawing.Point(589, 117);
            this.btnGenerateScript.Name = "btnGenerateScript";
            this.btnGenerateScript.Size = new System.Drawing.Size(232, 41);
            this.btnGenerateScript.TabIndex = 10;
            this.btnGenerateScript.TabStop = true;
            this.btnGenerateScript.Text = "GenerateCAPL";
            this.btnGenerateScript.UseVisualStyleBackColor = false;
            this.btnGenerateScript.CheckedChanged += new System.EventHandler(this.btnGenerateScript_CheckedChanged);
            // 
            // btnExtractDiagSheet
            // 
            this.btnExtractDiagSheet.Anchor = System.Windows.Forms.AnchorStyles.None;
            this.btnExtractDiagSheet.AutoSize = true;
            this.btnExtractDiagSheet.BackColor = System.Drawing.Color.Transparent;
            this.btnExtractDiagSheet.Font = new System.Drawing.Font("Trebuchet MS", 17F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnExtractDiagSheet.Location = new System.Drawing.Point(43, 117);
            this.btnExtractDiagSheet.Name = "btnExtractDiagSheet";
            this.btnExtractDiagSheet.Size = new System.Drawing.Size(210, 41);
            this.btnExtractDiagSheet.TabIndex = 11;
            this.btnExtractDiagSheet.TabStop = true;
            this.btnExtractDiagSheet.Text = "Extract DID\'s";
            this.btnExtractDiagSheet.UseVisualStyleBackColor = false;
            this.btnExtractDiagSheet.CheckedChanged += new System.EventHandler(this.btnExtractDiagSheet_CheckedChanged);
            // 
            // textBoxDiagnostics
            // 
            this.textBoxDiagnostics.Anchor = System.Windows.Forms.AnchorStyles.None;
            this.textBoxDiagnostics.Font = new System.Drawing.Font("Microsoft Sans Serif", 17F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.textBoxDiagnostics.Location = new System.Drawing.Point(403, 245);
            this.textBoxDiagnostics.Name = "textBoxDiagnostics";
            this.textBoxDiagnostics.Size = new System.Drawing.Size(418, 40);
            this.textBoxDiagnostics.TabIndex = 13;
            this.textBoxDiagnostics.TextChanged += new System.EventHandler(this.textBoxDiagnostics_TextChanged);
            // 
            // btnDiagSelectDoc
            // 
            this.btnDiagSelectDoc.Anchor = System.Windows.Forms.AnchorStyles.None;
            this.btnDiagSelectDoc.BackgroundImage = global::MFPCAutoRig.Properties.Resources.Word;
            this.btnDiagSelectDoc.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Zoom;
            this.btnDiagSelectDoc.Location = new System.Drawing.Point(841, 241);
            this.btnDiagSelectDoc.Name = "btnDiagSelectDoc";
            this.btnDiagSelectDoc.Size = new System.Drawing.Size(53, 44);
            this.btnDiagSelectDoc.TabIndex = 14;
            this.btnDiagSelectDoc.UseVisualStyleBackColor = true;
            this.btnDiagSelectDoc.Click += new System.EventHandler(this.btnWordDoc_Click);
            // 
            // btnProcess
            // 
            this.btnProcess.Anchor = System.Windows.Forms.AnchorStyles.None;
            this.btnProcess.BackColor = System.Drawing.Color.Transparent;
            this.btnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnProcess.Font = new System.Drawing.Font("Trebuchet MS", 13.8F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnProcess.Location = new System.Drawing.Point(476, 357);
            this.btnProcess.Name = "btnProcess";
            this.btnProcess.Size = new System.Drawing.Size(301, 60);
            this.btnProcess.TabIndex = 18;
            this.btnProcess.Text = "Generate Excel";
            this.btnProcess.UseVisualStyleBackColor = false;
            this.btnProcess.Click += new System.EventHandler(this.btnProcess_Click);
            // 
            // btnGenerateTestCase
            // 
            this.btnGenerateTestCase.Anchor = System.Windows.Forms.AnchorStyles.None;
            this.btnGenerateTestCase.AutoSize = true;
            this.btnGenerateTestCase.BackColor = System.Drawing.Color.Transparent;
            this.btnGenerateTestCase.Font = new System.Drawing.Font("Trebuchet MS", 17F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnGenerateTestCase.Location = new System.Drawing.Point(281, 117);
            this.btnGenerateTestCase.Name = "btnGenerateTestCase";
            this.btnGenerateTestCase.Size = new System.Drawing.Size(281, 41);
            this.btnGenerateTestCase.TabIndex = 19;
            this.btnGenerateTestCase.TabStop = true;
            this.btnGenerateTestCase.Text = "GenerateTestCase";
            this.btnGenerateTestCase.UseVisualStyleBackColor = false;
            this.btnGenerateTestCase.CheckedChanged += new System.EventHandler(this.btnGenerateTestCase_CheckedChanged);
            // 
            // btnReportConversion
            // 
            this.btnReportConversion.Anchor = System.Windows.Forms.AnchorStyles.None;
            this.btnReportConversion.AutoSize = true;
            this.btnReportConversion.BackColor = System.Drawing.Color.Transparent;
            this.btnReportConversion.Font = new System.Drawing.Font("Trebuchet MS", 17F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnReportConversion.Location = new System.Drawing.Point(863, 117);
            this.btnReportConversion.Name = "btnReportConversion";
            this.btnReportConversion.Size = new System.Drawing.Size(279, 41);
            this.btnReportConversion.TabIndex = 20;
            this.btnReportConversion.TabStop = true;
            this.btnReportConversion.Text = "ReportConversion";
            this.btnReportConversion.UseVisualStyleBackColor = false;
            this.btnReportConversion.CheckedChanged += new System.EventHandler(this.radioButton1_CheckedChanged);
            // 
            // DiagLabel
            // 
            this.DiagLabel.Anchor = System.Windows.Forms.AnchorStyles.None;
            this.DiagLabel.AutoSize = true;
            this.DiagLabel.BackColor = System.Drawing.Color.Transparent;
            this.DiagLabel.Font = new System.Drawing.Font("Trebuchet MS", 17F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DiagLabel.GradientAngle = 90F;
            this.DiagLabel.GradientBottom = System.Drawing.Color.MediumVioletRed;
            this.DiagLabel.GradientTop = System.Drawing.Color.DodgerBlue;
            this.DiagLabel.Location = new System.Drawing.Point(144, 248);
            this.DiagLabel.Name = "DiagLabel";
            this.DiagLabel.Size = new System.Drawing.Size(228, 37);
            this.DiagLabel.TabIndex = 12;
            this.DiagLabel.Text = "Select Diag Doc";
            // 
            // DiagForm
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 16F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(195)))), ((int)(((byte)(223)))), ((int)(((byte)(254)))));
            this.ClientSize = new System.Drawing.Size(1160, 531);
            this.Controls.Add(this.btnReportConversion);
            this.Controls.Add(this.btnGenerateTestCase);
            this.Controls.Add(this.btnProcess);
            this.Controls.Add(this.btnDiagSelectDoc);
            this.Controls.Add(this.textBoxDiagnostics);
            this.Controls.Add(this.DiagLabel);
            this.Controls.Add(this.btnExtractDiagSheet);
            this.Controls.Add(this.btnGenerateScript);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.None;
            this.Name = "DiagForm";
            this.Text = "DiagForm";
            this.Load += new System.EventHandler(this.DiagForm_Load);
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.RadioButton btnGenerateScript;
        private System.Windows.Forms.RadioButton btnExtractDiagSheet;
        private CustomLabel DiagLabel;
        private System.Windows.Forms.TextBox textBoxDiagnostics;
        private System.Windows.Forms.Button btnDiagSelectDoc;
        private System.Windows.Forms.Button btnProcess;
        private System.Windows.Forms.RadioButton btnGenerateTestCase;
        private System.Windows.Forms.RadioButton btnReportConversion;
    }
}