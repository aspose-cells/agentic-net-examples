// Title: C# example: measuring and comparing Excel row heights before and after AutoFitRows using Aspose.Cells
// Common Searches: how to get Excel row height in pixels with Aspose.Cells C# | compare row heights before and after AutoFitRows in Aspose.Cells | detect row height changes after AutoFitRows in .NET | C# code to log row height differences using Aspose.Cells | verify that AutoFitRows respects custom row height in Aspose.Cells
// Tags: Aspose.Cells GetRowHeightPixel API | Aspose.Cells AutoFitRows operation | Aspose.Cells set row height points | Excel row height comparison C# | Aspose.Cells save workbook Xlsx

using System;
using System.IO;
using Aspose.Cells;

namespace AutoFitRowsHeightComparison
{
    // The sample creates a workbook, fills rows with varied text, records each row's height in pixels, applies a custom height to one row, runs AutoFitRows on the worksheet, reads the heights again, logs any differences, and saves the file as an XLSX document.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting workbook will be saved
            string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "AutoFitRowsHeightComparison.xlsx");

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // 2. Populate some rows with content that will require different heights
                cells["A1"].PutValue("Short text"); // Row 0
                cells["A2"].PutValue("This is a considerably longer piece of text that should increase the row height when wrapped."); // Row 1
                cells["A3"].PutValue("Line 1\nLine 2\nLine 3"); // Row 2
                cells["A4"].PutValue("Wrapped text that is long enough to need multiple lines when the column width is limited."); // Row 3
                Style wrapStyle = cells["A4"].GetStyle();
                wrapStyle.IsTextWrapped = true;
                cells["A4"].SetStyle(wrapStyle);
                cells["A5"].PutValue(string.Empty); // Row 4

                // 3. Record the original row heights (in pixels)
                double[] beforeHeights = new double[5];
                Console.WriteLine("Row heights BEFORE AutoFitRows:");
                for (int row = 0; row <= 4; row++)
                {
                    beforeHeights[row] = cells.GetRowHeightPixel(row);
                    Console.WriteLine($"  Row {row + 1}: {beforeHeights[row]} px");
                }

                // 4. Set a custom height on one row to see that AutoFitRows respects it when OnlyAuto = false
                // Row index 1 (second row) to 30 points (~40 pixels)
                cells.SetRowHeight(1, 30); // height in points

                // 5. Perform AutoFitRows on the whole sheet (fits all rows)
                sheet.AutoFitRows();

                // 6. Record the new row heights after autofit
                Console.WriteLine("\nRow heights AFTER AutoFitRows:");
                for (int row = 0; row <= 4; row++)
                {
                    double afterHeight = cells.GetRowHeightPixel(row);
                    Console.WriteLine($"  Row {row + 1}: {afterHeight} px");
                }

                // 7. Compare and report differences
                Console.WriteLine("\nHeight adjustments:");
                for (int row = 0; row <= 4; row++)
                {
                    double before = beforeHeights[row];
                    double after = cells.GetRowHeightPixel(row);
                    double diff = after - before;
                    if (Math.Abs(diff) > 0.1) // consider a change significant if >0.1 pixel
                    {
                        Console.WriteLine($"  Row {row + 1} changed by {diff:F2} px (from {before:F2} to {after:F2})");
                    }
                    else
                    {
                        Console.WriteLine($"  Row {row + 1} unchanged (still {after:F2} px)");
                    }
                }

                // 8. Save the workbook so the user can visually verify the result
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
