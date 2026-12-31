using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeLinkedCellArrayConstantDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // -----------------------------------------------------------------
                // 2. Put a custom array constant into a cell using an array formula.
                //    The formula =SUM({1,2,3}) evaluates to 6.
                // -----------------------------------------------------------------
                const string targetCellName = "B2";
                cells[targetCellName].Formula = "=SUM({1,2,3})";

                // Calculate the formula so the cell contains the resulting value.
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 3. Add a rectangle shape to the worksheet.
                //    Parameters: AutoShapeType, upper left row, top offset,
                //                upper left column, left offset, height (pixels), width (pixels)
                // -----------------------------------------------------------------
                Shape shape = worksheet.Shapes.AddAutoShape(
                    AutoShapeType.Rectangle,   // shape type
                    2,                         // upper left row index (zero‑based)
                    0,                         // top offset in pixels
                    2,                         // upper left column index (zero‑based)
                    0,                         // left offset in pixels
                    80,                        // height in pixels
                    200);                      // width in pixels

                // -----------------------------------------------------------------
                // 4. Link the shape to the cell that holds the array constant result.
                // -----------------------------------------------------------------
                shape.LinkedCell = targetCellName;

                // Optional: give the shape a visible border and a caption.
                shape.Line.Weight = 1.5;
                shape.Line.DashStyle = MsoLineDashStyle.Solid;
                // Note: LineFormat does not expose a Color property in this API version.
                // If needed, use alternative styling methods supported by the library.
                shape.Text = $"Linked to {targetCellName}";

                // -----------------------------------------------------------------
                // 5. Display the linked cell address and its computed value.
                // -----------------------------------------------------------------
                Console.WriteLine($"Shape is linked to cell: {shape.LinkedCell}");
                Console.WriteLine($"Value in linked cell ({targetCellName}): {cells[targetCellName].StringValue}");

                // -----------------------------------------------------------------
                // 6. Save the workbook so you can open it in Excel and see the shape.
                // -----------------------------------------------------------------
                const string outputPath = "ShapeLinkedCellArrayConstantDemo.xlsx";

                // Ensure the directory exists before saving.
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
            finally
            {
                // Keep console window open when run outside of an IDE.
                Console.WriteLine("Press any key to exit...");
                Console.ReadKey();
            }
        }
    }
}