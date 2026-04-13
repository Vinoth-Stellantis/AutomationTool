using MFPCAutoRig.Forms;
using MFPCAutoRig.Properties;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace MFPCAutoRig
{
    public partial class FormMain : Form
    {
        private string _pdfNameNW, _pdfNameDA;
        private Intro_Form _mainForm;
        public FormMain()
        {
            InitializeComponent();

            // 1. Dock the left panel first
            leftGradientPanel.Dock = DockStyle.Left;

            // 2.Then, dock the top panel to fill the remaining top space
            topGradientPanel.Dock = DockStyle.Top;

            // The main content panel can then be docked to Fill
            //mainContentPanel.Dock = DockStyle.Fill;

            //customLabelMFPC.Parent = topGradientPanel;
           // customLabelMFPC.BackColor = Color.Transparent;

            //btnNetworkComparator.Padding = leftGradientPanel;
            btnNetworkComparator.BackColor = Color.Transparent;

            LoadForm(new Intro_Form());


           // customButton1.Location = new Point(customButton1.Location.X,
           //( (leftGradientPanel.Height) / 2)
           // );

            //InitializeComponent();
            _pdfNameNW = "Network Comparator Reference.pdf";
            _pdfNameDA = "Diagnostics Automation.pdf";

            customButton1.Location = new Point(
            257,
            (leftGradientPanel.Height /*- customButton1.Height*/) / 2);

            

            //// You can set the colors here
            //topGradientPanel.gradientStart = Color.FromArgb(67, 120, 219);
            //topGradientPanel.gradientMiddle = Color.FromArgb(240, 240, 255);
            //topGradientPanel.gradientEnd = Color.FromArgb(255, 255, 255);
            //topGradientPanel.gradientOrientation = GradientOrientation.Horizontal;

            //leftGradientPanel.gradientStart = Color.FromArgb(41, 128, 185);
            //leftGradientPanel.gradientMiddle = Color.FromArgb(52, 152, 219);
            //leftGradientPanel.gradientEnd = Color.FromArgb(127, 201, 255);
            //leftGradientPanel.gradientOrientation = GradientOrientation.Vertical;
        }


        private void FormMain_Load(object sender, EventArgs e)
        {
           // customLabelMFPC.Parent = topGradientPanel;
           // customLabelMFPC.BackColor = Color.Transparent;
            btnNetworkComparator.Parent = leftGradientPanel;
            btnNetworkComparator.BackColor = Color.Transparent;

            btnHome.Parent = topGradientPanel;
            btnHome.BackColor = Color.Transparent;
            



        }

        private void customButton1_Click(object sender, EventArgs e)
        {
            if (leftGradientPanel.Width > 75)
                timerMenu_Tick.Start();
            else
                timerMenuBack_Tick.Start();
        }

        private void timerMenu_Tick_Tick(object sender, EventArgs e)
        {
            if (leftGradientPanel.Width > 75)
            {
                leftGradientPanel.Width -= 25;
                customButton1.Location = new Point(
                    customButton1.Location.X - 25,
                    (leftGradientPanel.Height - customButton1.Height) / 2
                );
            }
            else
            {
                timerMenu_Tick.Stop();

                // Hide button text (only show icons)
                foreach (Control ctrl in leftGradientPanel.Controls)
                {
                    if (ctrl is Button btn && btn.Name != "customButton1")
                    {
                        // Save original text if not already saved
                        if (btn.Tag == null)
                            btn.Tag = btn.Text;

                        btn.Text = "";
                        btn.TextAlign = ContentAlignment.MiddleCenter;
                        btn.ImageAlign = ContentAlignment.MiddleCenter;
                    }
                }

                customButton1.Image = Resources.arrow_forward;
            }
        }

        private void timerMenuBack_Tick_Tick(object sender, EventArgs e)
        {
            if (leftGradientPanel.Width < 250)
            {
                leftGradientPanel.Width += 25;
                customButton1.Location = new Point(
                    customButton1.Location.X + 25,
                    (leftGradientPanel.Height - customButton1.Height) / 2
                );
            }
            else
            {
                timerMenuBack_Tick.Stop();

                // Restore button text
                foreach (Control ctrl in leftGradientPanel.Controls)
                {
                    if (ctrl is Button btn && btn.Tag != null && btn.Name != "customButton1")
                    {
                        btn.Text = btn.Tag.ToString();
                        btn.TextAlign = ContentAlignment.MiddleLeft;
                        btn.ImageAlign = ContentAlignment.MiddleLeft;
                    }
                }

                customButton1.Image = Resources.arrow_back;
            }
        }

        private void btnNetworkComparator_Click(object sender, EventArgs e)
        {
            btnHome.BackColor = Color.Transparent;
            btnDiagAutomation.BackColor = Color.Transparent;
            btnNetworkComparator.BackColor = Color.White;
            //btnHelper.BackColor = Color.Transparent;
            LoadForm(new NetworkComparatorForm());



        }

        private void btnDiagAutomation_Click(object sender, EventArgs e)
        {
            btnHome.BackColor = Color.Transparent;
            btnNetworkComparator.BackColor = Color.Transparent;
            btnDiagAutomation.BackColor = Color.White;
            //btnHelper.BackColor = Color.Transparent;
            LoadForm(new DiagForm());
        }

        private void btnHome_Click(object sender, EventArgs e)
        {
            btnNetworkComparator.BackColor = Color.Transparent;
            btnDiagAutomation.BackColor = Color.Transparent;
            //btnHelper.BackColor = Color.Transparent;
            btnHome.BackColor= Color.BlueViolet;
            LoadForm(new Intro_Form());
        }

        public void LoadForm(object Form) {
            if (this.Mainpanel.Controls.Count > 0)
                this.Mainpanel.Controls.RemoveAt(0);
            Form f = Form as Form;
            f.TopLevel = false;
            f.Dock = DockStyle.Fill;
            this.Mainpanel.Controls.Add(f);
            this.Mainpanel.Tag = f;
            f.Show();

        }

        private void label1_Click(object sender, EventArgs e)
        {

        }

        private void Mainpanel_Paint(object sender, PaintEventArgs e)
        {

        }

        private void btnHelper_Click(object sender, EventArgs e)
        {
            btnHome.BackColor = Color.Transparent;
            btnDiagAutomation.BackColor = Color.Transparent;
            btnNetworkComparator.BackColor = Color.Transparent;
            //btnHelper.BackColor = Color.BlueViolet;
            LoadForm(new HelperForm());
        }

        private void helpToolStripMenuItem_Click(object sender, EventArgs e)
        {

        }

        private void networkComparatorToolStripMenuItem1_Click(object sender, EventArgs e)
        {
            OpenPdfNetworkComparator();
        }

        private void HelperForm_Load(object sender, EventArgs e)
        {
            //  OpenPdf();
        }


        private void OpenPdfNetworkComparator()
        {
            string pdfPath = Path.Combine(
                AppDomain.CurrentDomain.BaseDirectory,
                "HelpPDF",
                _pdfNameNW);

            //MessageBox.Show(pdfPath); // DEBUG

            if (!File.Exists(pdfPath))
            {
                MessageBox.Show("PDF NOT FOUND");
                return;
            }

            System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
            {
                FileName = pdfPath,
                UseShellExecute = true
            });
        }

        private void diagAutomationToolStripMenuItem1_Click(object sender, EventArgs e)
        {
            OpenPdfDiagAutomation();
        }

        private void leftGradientPanel_Paint(object sender, PaintEventArgs e)
        {

        }

        private void btnE2EValidator_Click(object sender, EventArgs e)
        {
            btnHome.BackColor = Color.Transparent;
            btnDiagAutomation.BackColor = Color.Transparent;
            btnNetworkComparator.BackColor = Color.Transparent;
            btnE2EValidator.BackColor = Color.White;
            //btnHelper.BackColor = Color.Transparent;
            LoadForm(new E2EForm());
        }

        private void OpenPdfDiagAutomation()
        {
            string pdfPath = Path.Combine(
                AppDomain.CurrentDomain.BaseDirectory,
                "HelpPDF",
                _pdfNameDA);

            //MessageBox.Show(pdfPath); // DEBUG

            if (!File.Exists(pdfPath))
            {
                MessageBox.Show("PDF NOT FOUND");
                return;
            }

            System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
            {
                FileName = pdfPath,
                UseShellExecute = true
            });
        }
    }
}
