using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace InsetShadowDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Add a rectangle shape that will contain the text
                // Parameters: upper left row, upper left column, upper left offsetX, offsetY, width, height
                Shape shape = sheet.Shapes.AddRectangle(2, 1, 0, 0, 300, 100);

                // Set the text that will appear inside the shape
                shape.Text = "Inset Shadow Text";

                // Apply an inner shadow (inset effect) to the shape
                shape.ShadowEffect.PresetType = PresetShadowType.InsideCenter;

                // Fine‑tune the inner shadow to make it subtle
                shape.ShadowEffect.Transparency = 0.6;   // 60 % transparent (lighter)
                shape.ShadowEffect.Blur = 5;            // Small blur
                shape.ShadowEffect.Distance = 2;        // Very short distance
                shape.ShadowEffect.Angle = 135;         // Direction of the light source
                shape.ShadowEffect.Size = 1.0;          // Neutral size (ignored for inner shadows)

                // Optional: format the text for better visibility
                shape.Font.Color = Color.Black;
                shape.Font.Size = 14;
                shape.Font.IsBold = true;

                // Align the text within the shape
                shape.TextHorizontalAlignment = TextAlignmentType.Center;
                shape.TextVerticalAlignment = TextAlignmentType.Center;

                // Save the workbook
                string outputPath = "InsetShadowDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The shape contains text with an inner (inset) shadow effect.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}