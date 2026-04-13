namespace MFPCAutoRig.Forms
{
    partial class HelperForm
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
            this.btnOpenHelp = new MFPCAutoRig.CustomButton();
            this.SuspendLayout();
            // 
            // btnOpenHelp
            // 
            this.btnOpenHelp.BackColor = System.Drawing.Color.Transparent;
            this.btnOpenHelp.FlatAppearance.BorderSize = 0;
            this.btnOpenHelp.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnOpenHelp.Font = new System.Drawing.Font("Trebuchet MS", 15F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnOpenHelp.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.btnOpenHelp.Location = new System.Drawing.Point(311, 117);
            this.btnOpenHelp.Name = "btnOpenHelp";
            this.btnOpenHelp.Padding = new System.Windows.Forms.Padding(8, 0, 0, 0);
            this.btnOpenHelp.Size = new System.Drawing.Size(214, 42);
            this.btnOpenHelp.TabIndex = 5;
            this.btnOpenHelp.Text = "Help";
            this.btnOpenHelp.TextImageRelation = System.Windows.Forms.TextImageRelation.ImageAboveText;
            this.btnOpenHelp.UseVisualStyleBackColor = false;
            this.btnOpenHelp.Click += new System.EventHandler(this.btnOpenHelp_Click_1);
            // 
            // HelperForm
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 16F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(195)))), ((int)(((byte)(223)))), ((int)(((byte)(254)))));
            this.ClientSize = new System.Drawing.Size(879, 376);
            this.Controls.Add(this.btnOpenHelp);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.None;
            this.Name = "HelperForm";
            this.Text = "HelperForm";
            this.Load += new System.EventHandler(this.HelperForm_Load);
            this.ResumeLayout(false);

        }

        #endregion

        private CustomButton btnOpenHelp;
    }
}