using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsShadowDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Add a rectangle shape (you can choose any shape you prefer)
                // Parameters: upper left row, upper left column, upper left offset in pixels,
                // upper left offset in pixels, width in points, height in points
                Shape shape = worksheet.Shapes.AddRectangle(2, 1, 0, 0, 200, 100);

                // Apply an outer shadow preset
                // Example preset: OffsetBottom (an outer shadow)
                shape.ShadowEffect.PresetType = PresetShadowType.OffsetBottom;

                // Set the transparency of the shadow to 40% (0.4)
                shape.ShadowEffect.Transparency = 0.4;

                // Optionally, you can adjust other shadow properties if desired
                // shape.ShadowEffect.Color = workbook.CreateCellsColor();
                // shape.ShadowEffect.Color.Color = System.Drawing.Color.Gray;
                // shape.ShadowEffect.Distance = 10;
                // shape.ShadowEffect.Blur = 20;

                // Save the workbook to a file
                string outputPath = "output.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Shadow preset applied and transparency set to 40%.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}