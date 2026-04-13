using MFPCAutoRig.Properties;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Forms;
using System.Windows.Input; // Often needed for drag-and-drop events
using System.Xml.Linq;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;

namespace MFPCAutoRig.Forms
{
    public partial class NetworkComparatorForm : Form
    {
        public NetworkComparatorForm()
        {
            InitializeComponent();
            NewFileLabel.Text = "Select New dbc";
            OldFileLabel.Text = "Select Old dbc";
            btnProcessFiles.Text = "Process dbc";
            btnDBC.Checked = true;
        }

        private void NCPanel_Paint(object sender, PaintEventArgs e)
        {

        }

        private void btnDBC_CheckedChanged(object sender, EventArgs e)
        {
            btnOldFile.Image = Resources.dbc;
            btnNewFile.Image = Resources.dbc;
            NewFileLabel.Text = "Select New dbc";
            OldFileLabel.Text = "Select Old dbc";
            btnProcessFiles.Text = "Process dbc";
            //btnDBC.Checked = true;
        }

        private void btnLDF_CheckedChanged(object sender, EventArgs e)
        {
            btnOldFile.Image = Resources.ldf;
            btnNewFile.Image = Resources.ldf;
            NewFileLabel.Text = "Select New ldf";
            OldFileLabel.Text = "Select Old ldf";
            btnProcessFiles.Text = "Process ldf";
            //btnLDF.Checked = true;

        }

        private void btnOldFile_Click(object sender, EventArgs e)
        {
            if (btnDBC.Checked)
            {
                OpenFileDialog ofd = new OpenFileDialog();
                ofd.Filter = "DBC Files|*.dbc";

                if (ofd.ShowDialog() == DialogResult.OK)
                {
                    textBoxOld.Text = ofd.FileName;

                }
            }
            else
            {
                OpenFileDialog ofd = new OpenFileDialog();
                ofd.Filter = "LDF Files|*.ldf";

                if (ofd.ShowDialog() == DialogResult.OK)
                {
                    textBoxOld.Text = ofd.FileName;

                }

            }
        }

        private void btnNewFile_Click(object sender, EventArgs e)
        {
            if (btnDBC.Checked)
            {
                OpenFileDialog ofd = new OpenFileDialog();
                ofd.Filter = "DBC Files|*.dbc";

                if (ofd.ShowDialog() == DialogResult.OK)
                {
                    textBoxNew.Text = ofd.FileName;

                }
            }
            else
            {
                OpenFileDialog ofd = new OpenFileDialog();
                ofd.Filter = "LDF Files|*.ldf";

                if (ofd.ShowDialog() == DialogResult.OK)
                {
                    textBoxNew.Text = ofd.FileName;

                }

            }
        }

        private async void btnProcessFiles_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(textBoxOld.Text) || string.IsNullOrWhiteSpace(textBoxNew.Text))
            {
                MessageBox.Show("Please select both Old and New files.");
                return;
            }

            string oldFilePath = textBoxOld.Text;
            string newFilePath = textBoxNew.Text;

            string oldExt = Path.GetExtension(oldFilePath).ToLower();
            string newExt = Path.GetExtension(newFilePath).ToLower();

            string toolPath = "";
            string arguments = "";
            string fileType = "";
            string defaultExcelName = "";

            if (oldExt == ".dbc" && newExt == ".dbc")
            {
                // === DBC comparison (EXE) ===
                toolPath = Path.Combine(Application.StartupPath, "Executable", "parse_dbc.exe");
                fileType = "DBC";
                defaultExcelName = Path.GetFileNameWithoutExtension(oldFilePath) +
                                    " & " +
                                    Path.GetFileNameWithoutExtension(newFilePath) +
                                    "_dbc_differences.xlsx";
                arguments = $"\"{oldFilePath}\" \"{newFilePath}\"";
            }
            else if (oldExt == ".ldf" && newExt == ".ldf")
            {
                // === LDF comparison (EXE) ===
                toolPath = Path.Combine(Application.StartupPath, "Executable", "ldf.exe");
                fileType = "LDF";
                defaultExcelName = Path.GetFileNameWithoutExtension(oldFilePath) +
                                    " & " +
                                    Path.GetFileNameWithoutExtension(newFilePath) +
                                    "_ldf_differences.xlsx";
                arguments = $"\"{oldFilePath}\" \"{newFilePath}\"";
            }
            else
            {
                MessageBox.Show("Please select files with the same extension (.dbc or .ldf).");
                return;
            }

            if (!File.Exists(toolPath))
            {
                MessageBox.Show($"{fileType} comparison tool not found: {toolPath}",
                    "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            SaveFileDialog sfd = new SaveFileDialog
            {
                Filter = "Excel Files|*.xlsx",
                FileName = defaultExcelName
            };

            if (sfd.ShowDialog() != DialogResult.OK) return;

            string excelPath = sfd.FileName;

            // Add Excel path as last argument
            arguments += $" \"{excelPath}\"";

            ProgressForm progressForm = new ProgressForm();
            progressForm.Show();
            progressForm.Refresh();

            try
            {
                string output = "";
                string errors = "";

                await Task.Run(() =>
                {
                    ProcessStartInfo psi = new ProcessStartInfo
                    {
                        FileName = toolPath,
                        Arguments = arguments,
                        RedirectStandardOutput = true,
                        RedirectStandardError = true,
                        UseShellExecute = false,
                        CreateNoWindow = true
                    };

                    using (Process p = Process.Start(psi))
                    {
                        output = p.StandardOutput.ReadToEnd();
                        errors = p.StandardError.ReadToEnd();
                        p.WaitForExit();
                    }
                });

                progressForm.Close();

                if (!string.IsNullOrEmpty(errors))
                {
                    MessageBox.Show($"{fileType} Comparison Error:\r\n" + errors,
                        "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                else
                {
                    MessageBox.Show($"{fileType} Comparison Completed!\r\n" + output,
                        "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                progressForm.Close();
                MessageBox.Show("C# Exception:\r\n" + ex.Message,
                    "Exception", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

    }
}
