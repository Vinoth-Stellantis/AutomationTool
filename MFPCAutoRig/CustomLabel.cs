using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using static System.Net.Mime.MediaTypeNames;
using static System.Windows.Forms.VisualStyles.VisualStyleElement.TextBox;

namespace MFPCAutoRig
{
    internal class CustomLabel:Label
    {
        public Color GradientTop { get; set; } = Color.DodgerBlue;
        public Color GradientBottom { get; set; } = Color.MediumVioletRed;
        public float GradientAngle { get; set; } = 90f; // 90 = top→bottom, 0 = left→right

        protected override void OnPaint(PaintEventArgs e)
        {
            // Clear background → makes only text visible
            //e.Graphics.Clear(Parent.BackColor);

            using (LinearGradientBrush brush = new LinearGradientBrush(ClientRectangle, GradientTop, GradientBottom, GradientAngle))
            {
                StringFormat sf = new StringFormat();
                if (TextAlign == ContentAlignment.MiddleCenter) sf.Alignment = StringAlignment.Center;
                if (TextAlign == ContentAlignment.MiddleRight) sf.Alignment = StringAlignment.Far;
                sf.LineAlignment = StringAlignment.Center;

                e.Graphics.DrawString(Text, Font, brush, ClientRectangle, sf);
            }
        }
    }
}
