using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeLinkedToIfCell
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Determine output directory and file paths
                string outputDir = Directory.GetCurrentDirectory();
                string outputPath = Path.Combine(outputDir, "ShapeLinkedToIfCell.xlsx");

                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Demo";

                // 2. Populate data and an IF formula
                //    B1 = 15, C1 = 10 -> condition true, result "Pass"
                sheet.Cells["B1"].PutValue(15);
                sheet.Cells["C1"].PutValue(10);
                sheet.Cells["A1"].Formula = "=IF(B1>C1,\"Pass\",\"Fail\")";

                // 3. Calculate formulas so that A1 contains the evaluated result
                workbook.CalculateFormula();

                // 4. Add a rectangle shape that will display the result of the IF formula
                //    The shape is placed starting at row 3, column 1 (zero‑based indices)
                int upperLeftRow = 3;      // Row index (zero based)
                int upperLeftColumn = 1;   // Column index (zero based)
                int height = 60;           // Height in pixels
                int width = 200;           // Width in pixels

                ShapeCollection shapes = sheet.Shapes;
                // AddAutoShape parameters: type, upperLeftRow, upperLeftColumn, lowerRightRow, lowerRightColumn, height, width
                Shape rect = shapes.AddAutoShape(
                    AutoShapeType.Rectangle,
                    upperLeftRow, upperLeftColumn,
                    upperLeftRow, upperLeftColumn,
                    height, width);

                // 5. Basic appearance (line weight only – other properties may not be available in all versions)
                rect.Line.Weight = 1.5; // Line thickness in points

                // 6. Set the shape's text to the evaluated value of the IF cell
                rect.Text = sheet.Cells["A1"].StringValue;
                rect.Font.Size = 12;
                rect.Font.IsBold = true;
                rect.TextHorizontalAlignment = TextAlignmentType.Center;
                rect.TextVerticalAlignment = TextAlignmentType.Center;

                // 7. Save the workbook with the shape linked to the IF result
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to: {outputPath}");

                // -----------------------------------------------------------------
                // Demonstrate that the shape reflects a changed conditional output
                // -----------------------------------------------------------------
                // Change the data so the IF condition becomes false
                sheet.Cells["B1"].PutValue(5); // Now B1 < C1
                // Re‑calculate formulas
                workbook.CalculateFormula();
                // Update the shape's text to the new result
                rect.Text = sheet.Cells["A1"].StringValue;

                // Save the updated workbook
                string updatedPath = Path.Combine(outputDir, "ShapeLinkedToIfCell_Updated.xlsx");
                workbook.Save(updatedPath, SaveFormat.Xlsx);
                Console.WriteLine($"Updated workbook saved to: {updatedPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}