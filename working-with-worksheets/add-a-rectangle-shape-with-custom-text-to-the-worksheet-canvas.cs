using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsRectangleWithText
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

                // Get the ShapeCollection from the worksheet
                ShapeCollection shapes = worksheet.Shapes;

                // Define rectangle position and size (in pixels)
                int topRow = 2;      // Row 3 (0‑based)
                int top = 0;         // No vertical offset
                int leftColumn = 2;  // Column C (0‑based)
                int left = 0;        // No horizontal offset
                int height = 100;    // Height in pixels
                int width = 200;     // Width in pixels

                // Add a rectangle shape to the worksheet
                RectangleShape rectangle = shapes.AddRectangle(topRow, top, leftColumn, left, height, width);

                // Set placement so the shape moves with cells (optional)
                rectangle.Placement = PlacementType.MoveAndSize;

                // Set custom text inside the rectangle
                rectangle.Text = "Custom Text Inside Rectangle";

                // Format the rectangle fill
                rectangle.Fill.FillType = FillType.Solid;
                rectangle.Fill.SolidFill.Color = Color.LightYellow;

                // Format the rectangle border (line)
                rectangle.Line.Weight = 2.0; // line thickness
                rectangle.Line.DashStyle = MsoLineDashStyle.Solid;
                rectangle.Line.SolidFill.Color = Color.DarkOrange; // correct way to set line color

                // Format the text
                rectangle.Font.Color = Color.DarkBlue;
                rectangle.Font.Size = 12;
                rectangle.Font.IsBold = true;
                rectangle.Font.Name = "Arial";

                // Save the workbook
                string outputPath = "RectangleWithText.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the rectangle shape:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}