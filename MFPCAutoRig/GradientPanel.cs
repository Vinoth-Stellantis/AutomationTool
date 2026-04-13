using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace MFPCAutoRig
{
    // A custom enumeration to specify the gradient's direction
    public enum GradientOrientation
    {
        Vertical,
        Horizontal
    }

    // A custom Panel control that supports a three-color gradient
    public class GradientPanel : Panel
    {
        // Public properties to set the colors from outside the class
        public Color gradientStart { get; set; }
        public Color gradientMiddle { get; set; }
        public Color gradientEnd { get; set; }

        // Public property to set the gradient's direction (Vertical by default)
        public GradientOrientation gradientOrientation { get; set; } = GradientOrientation.Vertical;

        // The overridden OnPaint method is where the drawing logic resides
        protected override void OnPaint(PaintEventArgs e)
        {
            // Determine the angle based on the selected orientation
            float angle = (gradientOrientation == GradientOrientation.Vertical) ? 90F : 0F;

            // Use a 'using' statement to ensure the brush is automatically disposed of
            using (var brush = new LinearGradientBrush(this.ClientRectangle, Color.Empty, Color.Empty, angle))
            {
                // Create a ColorBlend to define the colors and their positions
                var colorBlend = new ColorBlend(3);

                // Assign the start, middle, and end colors to the ColorBlend
                colorBlend.Colors = new Color[] { gradientStart, gradientMiddle, gradientEnd };

                // Assign the positions for the colors (0% for start, 50% for middle, 100% for end)
                colorBlend.Positions = new float[] { 0.0f, 0.5f, 1.0f };

                // Apply the ColorBlend to the brush
                brush.InterpolationColors = colorBlend;

                // Fill the entire panel with the gradient
                e.Graphics.FillRectangle(brush, this.ClientRectangle);
            }

            // Call the base class's OnPaint to ensure other drawing operations are performed
            base.OnPaint(e);
        }
    }
}