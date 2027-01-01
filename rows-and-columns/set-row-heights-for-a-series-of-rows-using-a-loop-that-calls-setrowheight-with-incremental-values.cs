// Title: How to set incremental row heights in an Excel worksheet using Aspose.Cells for .NET (C# loop example)
// Common Searches: C# Aspose.Cells set different row heights in a loop | increase Excel row height by 2 points per row using Aspose.Cells | programmatically adjust row height points in .NET workbook | Aspose.Cells SetRowHeight for multiple rows example | loop through rows to assign custom heights in C# Excel file
// Tags: Aspose.Cells SetRowHeight C# | incremental row height Excel .NET | loop set row height points | dynamic row height assignment Aspose.Cells | Excel workbook row height automation

using System;
using System.IO;
using Aspose.Cells;

namespace RowHeightDemo
{
    // The example creates a new Workbook, writes labels to cells A1‑A10, then iterates rows 0‑9, setting each row's height to 15 points plus 2 points per row with sheet.Cells.SetRowHeight. It logs each height change and saves the file as RowHeightsDemo.xlsx, handling any exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and add some sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();                     // creates an empty workbook (default sheet)
                Worksheet sheet = workbook.Worksheets[0];              // get the first worksheet

                // Populate a few cells so we can see the effect of row height changes.
                sheet.Cells["A1"].PutValue("Row 0");
                sheet.Cells["A2"].PutValue("Row 1");
                sheet.Cells["A3"].PutValue("Row 2");
                sheet.Cells["A4"].PutValue("Row 3");
                sheet.Cells["A5"].PutValue("Row 4");
                sheet.Cells["A6"].PutValue("Row 5");
                sheet.Cells["A7"].PutValue("Row 6");
                sheet.Cells["A8"].PutValue("Row 7");
                sheet.Cells["A9"].PutValue("Row 8");
                sheet.Cells["A10"].PutValue("Row 9");

                // -----------------------------------------------------------------
                // 2. Set row heights directly using the Cells API.
                //    Height is expressed in points (1 point = 1/72 inch) and must be
                //    between 0 and 409.5 according to the API contract.
                // -----------------------------------------------------------------
                for (int row = 0; row < 10; row++)
                {
                    double height = 15.0 + row * 2.0; // start at 15 points, increase by 2 points per row
                    sheet.Cells.SetRowHeight(row, height);
                    Console.WriteLine($"Row {row} height set to {height} points.");
                }

                // -----------------------------------------------------------------
                // 3. Save the workbook with the new row heights.
                // -----------------------------------------------------------------
                string outputPath = "RowHeightsDemo.xlsx";

                // Ensure the directory exists (useful if a path is provided)
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
