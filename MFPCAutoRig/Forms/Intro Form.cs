using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace MFPCAutoRig.Forms
{
    public partial class Intro_Form : Form
    {
        
        public Intro_Form()
        {
            InitializeComponent();
            // Link the Resize event to your method manually
            //this.Resize += new EventHandler(IntroForm_Resize);
        }
        private void IntroForm_Resize(object sender, EventArgs e)
        {
            // Check if the window is maximized
            if (this.WindowState == FormWindowState.Maximized)
            {
                // Increase font size for full screen
                label1.Font = new Font(label1.Font.FontFamily, 14, FontStyle.Bold);
            }
            else if (this.WindowState == FormWindowState.Normal)
            {
                // Restore/decrease font size for smaller window
                label1.Font = new Font(label1.Font.FontFamily, 20, FontStyle.Regular);
            }
        }

        private void label1_Click(object sender, EventArgs e)
        {

        }
    }
}
