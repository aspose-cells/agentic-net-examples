using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using System.Drawing;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // -------------------------------------------------
            // 1. Set up data and a formula that will be used
            // -------------------------------------------------
            worksheet.Cells["A1"].PutValue("Item");
            worksheet.Cells["B1"].PutValue("Price");

            worksheet.Cells["A2"].PutValue("Apple");
            worksheet.Cells["B2"].PutValue(2.5);
            worksheet.Cells["A3"].PutValue("Orange");
            worksheet.Cells["B3"].PutValue(1.8);

            worksheet.Cells["A4"].PutValue("Total:");
            worksheet.Cells["B4"].Formula = "=SUM(B2:B3)";

            // Calculate formulas so the result is stored in B4
            workbook.CalculateFormula();

            // -------------------------------------------------
            // 2. Add a shape whose text is linked to the formula cell
            // -------------------------------------------------
            // Add a rectangle auto shape and obtain the Shape object directly
            Shape shape = worksheet.Shapes.AddAutoShape(
                AutoShapeType.Rectangle, // shape type
                5,   // upper left row (zero‑based)
                0,   // upper left column (zero‑based)
                5,   // upper left row offset (pixels)
                0,   // upper left column offset (pixels)
                30,  // height (pixels)
                200  // width (pixels)
            );

            // Link the shape's text to cell B4 (live result)
            shape.Text = "=B4";

            // Optional formatting for better appearance
            shape.TextHorizontalAlignment = TextAlignmentType.Center;
            shape.TextVerticalAlignment = TextAlignmentType.Center;
            shape.Font.Size = 12;
            shape.Font.IsBold = true;
            shape.Font.Color = Color.Blue;

            // -------------------------------------------------
            // 3. Save the workbook
            // -------------------------------------------------
            string outputPath = "ShapeLinkedToFormula.xlsx";

            // Ensure the output directory exists (if a directory is specified)
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            workbook.Save(outputPath, SaveFormat.Xlsx);

            // -------------------------------------------------
            // 4. Inform the user
            // -------------------------------------------------
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
            Console.WriteLine($"Cell B4 value (Total): {worksheet.Cells["B4"].StringValue}");
            Console.WriteLine("The rectangle shape's text is linked to B4 and will display the live result when opened in Excel.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}