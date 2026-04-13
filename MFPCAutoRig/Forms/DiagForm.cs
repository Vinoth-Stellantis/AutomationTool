using MFPCAutoRig.Properties;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace MFPCAutoRig.Forms
{
    public partial class DiagForm : Form
    {
        public DiagForm()
        {
            InitializeComponent();


            textBoxDiagnostics.Visible = true;
            DiagLabel.Visible = true;
            btnDiagSelectDoc.Visible = true;

            btnExtractDiagSheet.Checked = true;
            btnProcess.Text = "Generate Excel";

            // --- Drag & Drop setup ---
            this.AllowDrop = true;
            this.DragEnter += DiagForm_DragEnter;
            this.DragDrop += DiagForm_DragDrop;

            // Also allow dropping on text boxes
            textBoxDiagnostics.AllowDrop = true;
            textBoxDiagnostics.DragEnter += DiagForm_DragEnter;
            textBoxDiagnostics.DragDrop += DiagForm_DragDrop;



        }

        private void DiagForm_DragEnter(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                var files = (string[])e.Data.GetData(DataFormats.FileDrop);
                if (files != null && files.Length > 0 && files.Any(IsAllowedFile))
                {
                    e.Effect = DragDropEffects.Copy;
                    return;
                }
            }
            e.Effect = DragDropEffects.None;
        }

        private void DiagForm_DragDrop(object sender, DragEventArgs e)
        {
            var files = (string[])e.Data.GetData(DataFormats.FileDrop);
            if (files == null || files.Length == 0) return;

            var dropped = files.FirstOrDefault(IsAllowedFile);
            if (dropped == null) return;

            if (btnExtractDiagSheet.Checked)
            {
                if (IsWordFile(dropped))
                    textBoxDiagnostics.Text = dropped;
                else if (IsExcelFile(dropped))
                    textBoxDiagnostics.Text = dropped;
                else
                    MessageBox.Show("Drop a .docx file in Extract mode.");
            }
            else if (btnGenerateScript.Checked)
            {
                if (IsExcelFile(dropped))
                    textBoxDiagnostics.Text = dropped;
                else if (IsWordFile(dropped))
                    textBoxDiagnostics.Text = dropped;
                else
                    MessageBox.Show("Drop an Excel file (.xlsx/.xls/.csv) in Generate Script mode.");
            }
        }

        private bool IsAllowedFile(string path)
        {
            return IsWordFile(path) || IsExcelFile(path);
        }

        private bool IsWordFile(string path)
        {
            var ext = Path.GetExtension(path)?.ToLowerInvariant();
            return ext == ".docx" || ext == ".doc";
        }

        private bool IsExcelFile(string path)
        {
            var ext = Path.GetExtension(path)?.ToLowerInvariant();
            return ext == ".xlsx" || ext == ".xls" || ext == ".csv";
        }


        private void btnWordDoc_Click(object sender, EventArgs e)
        {
            //textBoxDiagnostics.Text = "";
            if (btnGenerateScript.Checked || btnGenerateTestCase.Checked)
            {
                textBoxDiagnostics.Text = "";
                OpenFileDialog ofd = new OpenFileDialog();
                ofd.Filter = "Excel Files|*.xlsx";


                if (ofd.ShowDialog() == DialogResult.OK)
                {
                    textBoxDiagnostics.Text = ofd.FileName;

                }

            }
            else if (btnExtractDiagSheet.Checked)
            {
                OpenFileDialog ofd = new OpenFileDialog();
                ofd.Filter = "Word Files|*.docx";

                if (ofd.ShowDialog() == DialogResult.OK)
                {
                    textBoxDiagnostics.Text = ofd.FileName;

                }

            }

            else {

                OpenFileDialog ofd = new OpenFileDialog();
                ofd.Filter = "HTML Files|*.html";

                if (ofd.ShowDialog() == DialogResult.OK)
                {
                    textBoxDiagnostics.Text = ofd.FileName;

                }
            }
        }

        private void btnExtractDiagSheet_CheckedChanged(object sender, EventArgs e)
        {
            textBoxDiagnostics.Text = "";
            textBoxDiagnostics.Visible = true;
            DiagLabel.Visible = true;
            btnDiagSelectDoc.Visible = true;
            DiagLabel.Text = "Seclect Diag Doc";
            btnDiagSelectDoc.Image = Resources.Word;
            btnProcess.Text = "Generate Excel";
        }

        private void btnGenerateScript_CheckedChanged(object sender, EventArgs e)
        {
            textBoxDiagnostics.Text = "";
            textBoxDiagnostics.Visible = true;
            DiagLabel.Visible = true;
            DiagLabel.Text = "Seclect Excel";
            btnDiagSelectDoc.Visible = true;
            btnDiagSelectDoc.Image = Resources.Excel;
            btnProcess.Text = "Generate CAPL";
        }

        private void btnGenerateTestCase_CheckedChanged(object sender, EventArgs e)
        {
            textBoxDiagnostics.Text = "";
            textBoxDiagnostics.Visible = true;
            DiagLabel.Visible = true;
            btnDiagSelectDoc.Visible = true;
            DiagLabel.Text = "Seclect Excel";
            btnDiagSelectDoc.Image = Resources.Excel;
            btnProcess.Text = "Generate TestCase";

        }

        private void radioButton1_CheckedChanged(object sender, EventArgs e)
        {
            textBoxDiagnostics.Text = "";
            textBoxDiagnostics.Visible = true;
            DiagLabel.Visible = true;
            btnDiagSelectDoc.Visible = true;
            DiagLabel.Text = "Seclect Report";
            btnDiagSelectDoc.Image = Resources.HTML;
            btnProcess.Text = "Convert Report";
        }

        
        private async void btnProcess_Click(object sender, EventArgs e)
        {
            // === 1. Paths to built EXEs (Assuming they are in an 'Executable' folder) ===
            string exeFolder = Path.Combine(Application.StartupPath, "Executable");

            string extractorExe = Path.Combine(exeFolder, "DIDConverter.exe");
            string caplGeneratorExe = Path.Combine(exeFolder, "CAPLGenerator.exe");
            string testCaseExe = Path.Combine(exeFolder, "GenerateTestCase.exe");
            string reportConverterExe = Path.Combine(exeFolder, "ConvertReport.exe");

            // === 2. Inputs from UI ===
            string diagPath = textBoxDiagnostics.Text?.Trim();
            bool hasDocx = !string.IsNullOrEmpty(diagPath) && File.Exists(diagPath);

            if (!hasDocx)
            {
                MessageBox.Show("Please select a valid input file to proceed.",
                    "Input required", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // === 3. Reusable runner (Executes EXE and returns stdout/stderr) ===
            Func<string, string, Task<(string outText, string errText)>> runExe = async (exePath, arguments) =>
            {
                if (!File.Exists(exePath))
                    return ("", $"Executable not found: {exePath}");

                return await Task.Run(() =>
                {
                    var psi = new ProcessStartInfo
                    {
                        FileName = exePath,
                        Arguments = arguments,
                        RedirectStandardOutput = true,
                        RedirectStandardError = true,
                        UseShellExecute = false,
                        CreateNoWindow = true
                    };

                    using (var p = Process.Start(psi))
                    {
                        string output = p.StandardOutput.ReadToEnd();
                        string errors = p.StandardError.ReadToEnd();
                        p.WaitForExit();
                        return (output, errors);
                    }
                });
            };

            ProgressForm progressForm = new ProgressForm();
            progressForm.Show();
            progressForm.Refresh();

            try
            {
                // --- FEATURE 1: Extract Diag Sheet + Generate CAPL ---
                if (btnExtractDiagSheet.Checked)
                {
                    // A. Save Excel Dialog
                    SaveFileDialog sfdExcel = new SaveFileDialog { Filter = "Excel Files|*.xlsx", FileName = Path.GetFileNameWithoutExtension(diagPath) + "_output.xlsx" };
                    if (sfdExcel.ShowDialog() != DialogResult.OK) { progressForm.Close(); return; }
                    string excelOutPath = sfdExcel.FileName;

                    // B. Run Extractor
                    string extractorArgs = $"\"{diagPath}\" \"{excelOutPath}\" \"DiagnosticMode\" 8";
                    var (exOut, exErr) = await runExe(extractorExe, extractorArgs);

                    // FIX: Change .StartsWith to .Contains
                    if (!string.IsNullOrEmpty(exErr) || !exOut.Contains("OK:"))
                    {
                        progressForm.Close();
                        // Displays the actual output so you can see the progress logs even on failure
                        MessageBox.Show("Extractor Error/Output:\r\n" + (string.IsNullOrEmpty(exErr) ? exOut : exErr),
                                        "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }
                    progressForm.Close();
                    // Success! You can now proceed to Feature C and D if you uncomment them.
                    MessageBox.Show("Extraction successful!\r\n" + exOut, "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }

                // --- FEATURE 2: Generate CAPL Directly ---
                else if (btnGenerateScript.Checked)
                {
                    SaveFileDialog sfdCapl = new SaveFileDialog { Filter = "CAPL Files|*.can;*.capl", FileName = Path.GetFileNameWithoutExtension(diagPath) + "_generated.can" };
                    if (sfdCapl.ShowDialog() != DialogResult.OK) { progressForm.Close(); return; }

                    var (outT, errT) = await runExe(caplGeneratorExe, $"\"{diagPath}\" \"{sfdCapl.FileName}\"");
                    progressForm.Close();
                    HandleFinalResult(outT, errT, "CAPL Generation");
                }

                // --- FEATURE 3: Report Conversion ---
                else if (btnReportConversion.Checked)
                {
                    SaveFileDialog sfdHtml = new SaveFileDialog { Filter = "HTML Files|*.html", FileName = Path.GetFileNameWithoutExtension(diagPath) + "_Interactive.html" };
                    if (sfdHtml.ShowDialog() != DialogResult.OK) { progressForm.Close(); return; }

                    var (outT, errT) = await runExe(reportConverterExe, $"\"{diagPath}\" \"{sfdHtml.FileName}\"");
                    progressForm.Close();
                    HandleFinalResult(outT, errT, "Report Conversion");
                }

                // --- FEATURE 4: Test Case Generation ---
                else if (btnGenerateTestCase.Checked)
                {
                    var (outT, errT) = await runExe(testCaseExe, $"\"{diagPath}\"");
                    progressForm.Close();
                    HandleFinalResult(outT, errT, "TestCase Generation");
                }
            }
            catch (Exception ex)
            {
                progressForm.Close();
                MessageBox.Show("C# Exception:\r\n" + ex.Message, "Exception", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // Helper to handle the "OK:" message logic from your backend
        private void HandleFinalResult(string output, string error, string processName)
        {
            if (!string.IsNullOrEmpty(error))
            {
                MessageBox.Show($"{processName} Error:\r\n{error}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else if (output.StartsWith("OK:"))
            {
                MessageBox.Show($"{processName} completed successfully.\r\n{output}", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else
            {
                MessageBox.Show($"{processName} finished.\r\nOutput:\r\n{output}", "Info", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        /*
        private async void btnProcess_Click(object sender, EventArgs e)
        {
            // === FIXED paths ===
            string pythonExe = @"C:\Users\t0355pb\AppData\Local\Programs\Python\Python313\python.exe"; // Python interpreter

            // Backend scripts (adjust to your actual backend filenames/locations)
            string scriptExtractDiag = @"C:\Users\t0355pb\source\repos\MFPC Automation Tool\MFPCAutoRig\Py\DID Converter.py";
            string scriptGenerateCapl = @"C:\Users\t0355pb\source\repos\MFPC Automation Tool\MFPCAutoRig\Py\CAPL Generator.py";
            string scriptGenerateTestcase = @"C:\Users\t0355pb\source\repos\MFPC Automation Tool\MFPCAutoRig\Py\Generate Test Case.py";
            string scriptCovertReport = @"C:\Users\t0355pb\source\repos\MFPC Automation Tool\MFPCAutoRig\Py\ConvertReport.py";

            // Validate python exe
            if (!File.Exists(pythonExe))
            {
                MessageBox.Show("Python executable not found:\r\n" + pythonExe,
                    "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            // Inputs from UI
            string DiagPath = textBoxDiagnostics.Text?.Trim();
            //string excelInputPath = textBoxExcel.Text?.Trim();

            bool hasDocx = !string.IsNullOrEmpty(DiagPath) && File.Exists(DiagPath);
            // bool hasExcel = !string.IsNullOrEmpty(excelInputPath) && File.Exists(excelInputPath);

            if (!hasDocx)
            {
                MessageBox.Show("Please select either the input DOCX file (to extract + generate) or the input Excel file (to generate CAPL).",
                    "Input required", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // Reusable runner as inline lambda (calls pythonExe with arguments)
            Func<string, Task<(string outText, string errText)>> runPython = async (arguments) =>
            {
                return await Task.Run(() =>
                {
                    var psi = new ProcessStartInfo
                    {
                        FileName = pythonExe,
                        Arguments = arguments,
                        RedirectStandardOutput = true,
                        RedirectStandardError = true,
                        UseShellExecute = false,
                        CreateNoWindow = true
                    };

                    string output = "";
                    string errors = "";
                    using (var p = Process.Start(psi))
                    {
                        output = p.StandardOutput.ReadToEnd();
                        errors = p.StandardError.ReadToEnd();
                        p.WaitForExit();
                    }
                    return (output, errors);
                });
            };

            ProgressForm progressForm = new ProgressForm();
            progressForm.Show();
            progressForm.Refresh();

            try
            {
                // If DOCX present => Extract -> then Generate CAPL using produced Excel
                if (hasDocx && btnExtractDiagSheet.Checked)
                {
                    // Check extractor script exists
                    if (!File.Exists(scriptExtractDiag))
                    {
                        progressForm.Close();
                        MessageBox.Show("Extractor script not found:\r\n" + scriptExtractDiag,
                            "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }

                    // Ask user for output Excel file (where extractor will save)
                    SaveFileDialog sfdExcel = new SaveFileDialog
                    {
                        Filter = "Excel Files|*.xlsx",
                        FileName = Path.GetFileNameWithoutExtension(DiagPath) + "_output.xlsx"
                    };
                    if (sfdExcel.ShowDialog() != DialogResult.OK)
                    {
                        progressForm.Close();
                        return;
                    }
                    string excelOutPath = sfdExcel.FileName;

                    // Optional parameters (hardcoded here; expose in UI if needed)
                    string heading = "DiagnosticMode";
                    int lookahead = 8;

                    // Build extractor args: "<script>" "<docxPath>" "<excelOutPath>" "<heading>" <lookahead>
                    string extractorArgs = $"\"{scriptExtractDiag}\" \"{DiagPath}\" \"{excelOutPath}\" \"{heading}\" {lookahead}";

                    // Run extractor
                    var (extractOut, extractErr) = await runPython(extractorArgs);

                    if (!string.IsNullOrEmpty(extractErr))
                    {
                        progressForm.Close();
                        MessageBox.Show("Extractor Python Error:\r\n" + extractErr,
                            "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }

                    if (string.IsNullOrEmpty(extractOut) || !extractOut.StartsWith("OK:"))
                    {
                        // Extraction finished but didn't signal OK:
                        progressForm.Close();
                        MessageBox.Show("Extraction finished.\r\nOutput:\r\n" + extractOut, "Info", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
                    }

                    // Extraction succeeded. Populate excel textbox for user convenience.
                    //textBoxExcel.Text = excelOutPath;

                    // Now run CAPL generator on produced excel
                    if (!File.Exists(scriptGenerateCapl))
                    {
                        progressForm.Close();
                        MessageBox.Show("CAPL generator script not found:\r\n" + scriptGenerateCapl,
                            "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }

                    // Ask user for output CAPL file
                    SaveFileDialog sfdCapl = new SaveFileDialog
                    {
                        Filter = "CAPL Files|*.can;|All Files|*.*",
                        FileName = Path.GetFileNameWithoutExtension(excelOutPath) + "_generated.can"
                    };
                    if (sfdCapl.ShowDialog() != DialogResult.OK)
                    {
                        progressForm.Close();
                        return;
                    }
                    string caplOutPath = sfdCapl.FileName;

                    string genArgs = $"\"{scriptGenerateCapl}\" \"{excelOutPath}\" \"{caplOutPath}\"";

                    var (genOut, genErr) = await runPython(genArgs);
                    progressForm.Close();

                    if (!string.IsNullOrEmpty(genErr))
                    {
                        MessageBox.Show("CAPL Generator Python Error:\r\n" + genErr,
                            "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }

                    if (!string.IsNullOrEmpty(genOut) && genOut.StartsWith("OK:"))
                    {
                        MessageBox.Show("Extraction and CAPL generation completed successfully.\r\n" + extractOut + "\r\n" + genOut,
                            "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    else
                    {
                        MessageBox.Show("CAPL generation finished.\r\nOutput:\r\n" + genOut,
                            "Info", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
                else if (hasDocx && btnGenerateScript.Checked)
                {
                    // Only Excel was provided -> run CAPL generator directly
                    if (!File.Exists(scriptGenerateCapl))
                    {
                        progressForm.Close();
                        MessageBox.Show("CAPL generator script not found:\r\n" + scriptGenerateCapl,
                            "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }

                    // Ask user for output CAPL file
                    SaveFileDialog sfdCapl = new SaveFileDialog
                    {
                        Filter = "CAPL Files|*.can;*.capl|All Files|*.*",
                        FileName = Path.GetFileNameWithoutExtension(DiagPath) + "_generated.can"
                    };
                    if (sfdCapl.ShowDialog() != DialogResult.OK)
                    {
                        progressForm.Close();
                        return;
                    }
                    string caplOutPath = sfdCapl.FileName;

                    string genArgs = $"\"{scriptGenerateCapl}\" \"{DiagPath}\" \"{caplOutPath}\"";

                    var (genOut, genErr) = await runPython(genArgs);
                    progressForm.Close();

                    if (!string.IsNullOrEmpty(genErr))
                    {
                        MessageBox.Show("CAPL Generator Python Error:\r\n" + genErr,
                            "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }

                    if (!string.IsNullOrEmpty(genOut) && genOut.StartsWith("OK:"))
                    {
                        MessageBox.Show("CAPL generation completed successfully.\r\n" + genOut,
                            "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    else
                    {
                        MessageBox.Show("CAPL generation finished.\r\nOutput:\r\n" + genOut,
                            "Info", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }

                else if (hasDocx && btnReportConversion.Checked)
                {
                    // Only Excel was provided -> run CAPL generator directly
                    if (!File.Exists(scriptCovertReport))
                    {
                        progressForm.Close();
                        MessageBox.Show("CAPL generator script not found:\r\n" + scriptCovertReport,
                            "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }

                    // Ask user for output CAPL file
                    SaveFileDialog sfdCapl = new SaveFileDialog
                    {
                        Filter = "HTML Files|*.html|All Files|*.*",
                        FileName = Path.GetFileNameWithoutExtension(DiagPath) + "_Interactive.html"
                    };
                    if (sfdCapl.ShowDialog() != DialogResult.OK)
                    {
                        progressForm.Close();
                        return;
                    }
                    string OutputFile = sfdCapl.FileName;

                    string genArgs = $"\"{scriptCovertReport}\" \"{DiagPath}\" \"{OutputFile}\"";

                    var (genOut, genErr) = await runPython(genArgs);
                    progressForm.Close();

                    if (!string.IsNullOrEmpty(genErr))
                    {
                        MessageBox.Show("Report Coverter Python Error:\r\n" + genErr,
                            "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }

                    if (!string.IsNullOrEmpty(genOut) && genOut.StartsWith("OK:"))
                    {
                        MessageBox.Show("Report Covertion completed successfully.\r\n" + genOut,
                            "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    else
                    {
                        MessageBox.Show("Report Covertion finished.\r\nOutput:\r\n" + genOut,
                            "Info", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }

                else if (hasDocx && btnGenerateTestCase.Checked)
                {

                    // Only Excel was provided -> run CAPL generator directly
                    if (!File.Exists(scriptGenerateTestcase))
                    {
                        progressForm.Close();
                        MessageBox.Show("CAPL generator script not found:\r\n" + scriptGenerateTestcase,
                            "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }

                    // Ask user for output CAPL file
                    //SaveFileDialog sfdCapl = new SaveFileDialog
                    //{
                    //    Filter = "CAPL Files|*.can;*.capl|All Files|*.*",
                    //    FileName = Path.GetFileNameWithoutExtension(DiagPath) + "_generated.can"
                    //};
                    //if (sfdCapl.ShowDialog() != DialogResult.OK)
                    //{
                    //    progressForm.Close();
                    //    return;
                    //}
                    // string caplOutPath = sfdCapl.FileName;

                    string genArgs = $"\"{scriptGenerateTestcase}\" \"{DiagPath}\"";

                    var (genOut, genErr) = await runPython(genArgs);
                    progressForm.Close();

                    if (!string.IsNullOrEmpty(genErr))
                    {
                        MessageBox.Show("TestCase Generator Python Error:\r\n" + genErr,
                            "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }

                    if (!string.IsNullOrEmpty(genOut) && genOut.StartsWith("OK:"))
                    {
                        MessageBox.Show("TestCase generation completed successfully.\r\n" + genOut,
                            "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    else
                    {
                        MessageBox.Show("TestCase generation finished.\r\nOutput:\r\n" + genOut,
                            "Info", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }



                }
            }
            catch (Exception ex)
            {
                progressForm.Close();
                MessageBox.Show("C# Exception:\r\n" + ex.Message,
                    "Exception", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        */
        //private async void btnProcess_Click(object sender, EventArgs e)
        //{
        //    // === Paths to built EXEs ===
        //    string extractorExe = Path.Combine(Application.StartupPath, "Executable", "DIDConverter.exe");    // built from docx_table_to_excel_with_posresp_backend.py
        //    string caplExe = Path.Combine(Application.StartupPath, "Executable", "Excel2CAPL.exe");          // built from excel_to_capl_backend.py

        //    // Inputs from UI
        //    string docxPath = textBoxWordDoc.Text?.Trim();
        //    string excelInputPath = textBoxExcel.Text?.Trim();

        //    bool hasDocx = !string.IsNullOrEmpty(docxPath) && File.Exists(docxPath);
        //    bool hasExcel = !string.IsNullOrEmpty(excelInputPath) && File.Exists(excelInputPath);

        //    if (!hasDocx && !hasExcel)
        //    {
        //        MessageBox.Show("Please select either the input DOCX file (to extract + generate) or the input Excel file (to generate CAPL).",
        //            "Input required", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        //        return;
        //    }

        //    // Simple runner that executes an EXE and returns stdout/stderr
        //    Func<string, string, Task<(string outText, string errText)>> runExe = async (exePath, arguments) =>
        //    {
        //        return await Task.Run(() =>
        //        {
        //            var psi = new ProcessStartInfo
        //            {
        //                FileName = exePath,
        //                Arguments = arguments,
        //                RedirectStandardOutput = true,
        //                RedirectStandardError = true,
        //                UseShellExecute = false,
        //                CreateNoWindow = true
        //            };

        //            string output = "";
        //            string errors = "";
        //            using (var p = Process.Start(psi))
        //            {
        //                output = p.StandardOutput.ReadToEnd();
        //                errors = p.StandardError.ReadToEnd();
        //                p.WaitForExit();
        //            }
        //            return (output, errors);
        //        });
        //    };

        //    ProgressForm progressForm = null;

        //    try
        //    {
        //        // *** Prefer Excel (CAPL generation) when an Excel path is present ***
        //        if (hasExcel)
        //        {
        //            if (!File.Exists(caplExe))
        //            {
        //                MessageBox.Show("CAPL generator executable not found:\r\n" + caplExe,
        //                    "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
        //                return;
        //            }

        //            SaveFileDialog sfdCan = new SaveFileDialog
        //            {
        //                Filter = "CAPL Files|*.can;*.capl|All Files|*.*",
        //                FileName = Path.GetFileNameWithoutExtension(excelInputPath) + "_generated.can"
        //            };
        //            if (sfdCan.ShowDialog() != DialogResult.OK)
        //            {
        //                return;
        //            }
        //            string caplOutPath = sfdCan.FileName;

        //            // Start progress AFTER output path chosen
        //            progressForm = new ProgressForm();
        //            progressForm.Show();
        //            progressForm.Refresh();

        //            string genArgs = $"\"{excelInputPath}\" \"{caplOutPath}\"";
        //            var (genOut, genErr) = await runExe(caplExe, genArgs);

        //            progressForm.Close();

        //            if (!string.IsNullOrEmpty(genErr))
        //            {
        //                MessageBox.Show("CAPL Generator Error:\r\n" + genErr, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
        //                return;
        //            }

        //            if (!string.IsNullOrEmpty(genOut) && genOut.StartsWith("OK:"))
        //                MessageBox.Show("CAPL generation completed.\r\n" + genOut, "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
        //            else
        //                MessageBox.Show("CAPL generation finished.\r\nOutput:\r\n" + genOut, "Info", MessageBoxButtons.OK, MessageBoxIcon.Information);
        //        }
        //        else if (hasDocx)
        //        {
        //            if (!File.Exists(extractorExe))
        //            {
        //                MessageBox.Show("Extractor executable not found:\r\n" + extractorExe,
        //                    "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
        //                return;
        //            }

        //            // ask where to save Excel
        //            SaveFileDialog sfd = new SaveFileDialog
        //            {
        //                Filter = "Excel Files|*.xlsx",
        //                FileName = Path.GetFileNameWithoutExtension(docxPath) + "_output.xlsx"
        //            };
        //            if (sfd.ShowDialog() != DialogResult.OK)
        //            {
        //                return;
        //            }
        //            string excelOutPath = sfd.FileName;

        //            string heading = "DiagnosticMode";
        //            int lookahead = 8;
        //            // build args for ExtractDiag.exe: "<docx> <excelOut> <heading> <lookahead>"
        //            string extractorArgs = $"\"{docxPath}\" \"{excelOutPath}\" \"{heading}\" {lookahead}";

        //            // Start progress AFTER output path chosen
        //            progressForm = new ProgressForm();
        //            progressForm.Show();
        //            progressForm.Refresh();

        //            var (extractOut, extractErr) = await runExe(extractorExe, extractorArgs);

        //            if (!string.IsNullOrEmpty(extractErr))
        //            {
        //                progressForm.Close();
        //                MessageBox.Show("Extractor Error:\r\n" + extractErr, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
        //                return;
        //            }

        //            if (string.IsNullOrEmpty(extractOut) || !extractOut.StartsWith("OK:"))
        //            {
        //                progressForm.Close();
        //                MessageBox.Show("Extraction finished.\r\nOutput:\r\n" + extractOut, "Info", MessageBoxButtons.OK, MessageBoxIcon.Information);
        //                return;
        //            }

        //            // success -> set textbox and run CAPL generator
        //            textBoxExcel.Text = excelOutPath;

        //            if (!File.Exists(caplExe))
        //            {
        //                progressForm.Close();
        //                MessageBox.Show("CAPL generator executable not found:\r\n" + caplExe,
        //                    "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
        //                return;
        //            }

        //            // ask where to save .can
        //            SaveFileDialog sfdCan = new SaveFileDialog
        //            {
        //                Filter = "CAPL Files|*.can;*.capl|All Files|*.*",
        //                FileName = Path.GetFileNameWithoutExtension(excelOutPath) + "_generated.can"
        //            };
        //            if (sfdCan.ShowDialog() != DialogResult.OK)
        //            {
        //                progressForm.Close();
        //                return;
        //            }
        //            string caplOutPath = sfdCan.FileName;

        //            string genArgs = $"\"{excelOutPath}\" \"{caplOutPath}\"";
        //            var (genOut, genErr) = await runExe(caplExe, genArgs);

        //            progressForm.Close();

        //            if (!string.IsNullOrEmpty(genErr))
        //            {
        //                MessageBox.Show("CAPL Generator Error:\r\n" + genErr, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
        //                return;
        //            }

        //            if (!string.IsNullOrEmpty(genOut) && genOut.StartsWith("OK:"))
        //                MessageBox.Show("Extraction and CAPL generation completed.\r\n" + extractOut + "\r\n" + genOut, "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
        //            else
        //                MessageBox.Show("CAPL generation finished.\r\nOutput:\r\n" + genOut, "Info", MessageBoxButtons.OK, MessageBoxIcon.Information);
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        if (progressForm != null)
        //        {
        //            progressForm.Close();
        //        }
        //        MessageBox.Show("C# Exception:\r\n" + ex.Message, "Exception", MessageBoxButtons.OK, MessageBoxIcon.Error);
        //    }
        //}


        private void btnExcel_Click(object sender, EventArgs e)
        {
            if (btnGenerateScript.Checked || btnGenerateTestCase.Checked)
            {
                textBoxDiagnostics.Text = "";
                OpenFileDialog ofd = new OpenFileDialog();
                ofd.Filter = "Excel Files|*.xlsx";


                if (ofd.ShowDialog() == DialogResult.OK)
                {
                    textBoxDiagnostics.Text = ofd.FileName;
                    
                }
                
            }
            else
            {
                OpenFileDialog ofd = new OpenFileDialog();
                ofd.Filter = "Word Files|*.docx";

                if (ofd.ShowDialog() == DialogResult.OK)
                {
                    textBoxDiagnostics.Text = ofd.FileName;

                }

            }
        }

        private void DiagForm_Load(object sender, EventArgs e)
        {

        }

        private void textBoxDiagnostics_TextChanged(object sender, EventArgs e)
        {

        }


    }
}
