using System;
using System.IO;
using System.Windows.Forms;

namespace MFPCAutoRig.Forms
{
    public partial class HelperForm : Form
    {
        private string _pdfName;

        // Constructor accepts PDF name
        public HelperForm()
        {
            InitializeComponent();
            _pdfName = "Sample.pdf";
        }

        private void HelperForm_Load(object sender, EventArgs e)
        {
          //  OpenPdf();
        }


        private void OpenPdf()
        {
            string pdfPath = Path.Combine(
                AppDomain.CurrentDomain.BaseDirectory,
                "HelpPDF",
                _pdfName);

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

        private void btnOpenHelp_Click_1(object sender, EventArgs e)
        {
            OpenPdf();
        }
    }
}
