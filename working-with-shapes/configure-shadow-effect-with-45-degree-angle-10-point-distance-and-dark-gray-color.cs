using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShadowEffectDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Add a rectangle shape to demonstrate the shadow effect
                // Parameters: upper left row, upper left column, upper left offset (pixels),
                // lower right row, lower right column, lower right offset (pixels)
                Shape shape = worksheet.Shapes.AddRectangle(2, 0, 2, 0, 150, 100);

                // Access the shadow effect of the shape
                ShadowEffect shadow = shape.ShadowEffect;

                // Set the required shadow properties
                shadow.Angle = 45;               // 45 degree lighting angle
                shadow.Distance = 10;            // 10 points distance

                // Create a CellsColor for dark gray and assign it to the shadow
                CellsColor darkGray = workbook.CreateCellsColor();
                darkGray.Color = Color.DarkGray; // System.Drawing.Color.DarkGray
                shadow.Color = darkGray;

                // Optional: make the shadow slightly transparent for better visibility
                shadow.Transparency = 0.2; // 20% transparent

                // Save the workbook to a file
                string outputPath = "ShadowEffectDemo.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Shadow Angle: {shadow.Angle}°");
                Console.WriteLine($"Shadow Distance: {shadow.Distance} points");
                Console.WriteLine($"Shadow Color (ARGB): {shadow.Color.Argb:X8}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while configuring the shadow effect:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}