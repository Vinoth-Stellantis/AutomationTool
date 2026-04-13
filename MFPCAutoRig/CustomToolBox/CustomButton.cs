using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace MFPCAutoRig
{
    public class CustomButton : Button
    {

            public CustomButton()
            {
                FlatStyle = FlatStyle.Flat;
                FlatAppearance.BorderSize = 0;
                BackColor = Color.Transparent;
                SetStyle(ControlStyles.Opaque, true);
            }

            protected override void OnPaintBackground(PaintEventArgs pevent)
            {
                // Do nothing → parent (gradient panel) paints background
            }
        

    }
}
