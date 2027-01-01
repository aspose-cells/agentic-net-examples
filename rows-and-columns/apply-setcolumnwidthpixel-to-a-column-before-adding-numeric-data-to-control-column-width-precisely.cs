// Title: Set column width in pixels before adding numeric data with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set column width in pixels before writing data | How to use SetColumnWidthPixel to fix column width for numeric values in Excel | C# example of setting Excel column A width to 150 pixels with Aspose.Cells | Set column width prior to populating cells using Aspose.Cells .NET API
// Tags: pixel‑based column width adjustment Aspose.Cells | pre‑define column width for numeric data C# | column width pixel method usage | first column width 150 pixels | Excel column formatting before data insertion

using System;
using System.IO;
using Aspose.Cells;

namespace SetColumnWidthPixelDemo
{
    // Creates a new workbook, applies SetColumnWidthPixel to set column A to 150 pixels before any data is written, inserts a series of numeric values into that column, ensures the output folder exists, and saves the file as Result.xlsx while handling exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the output Excel file
            string outputPath = "Result.xlsx";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook(); // creates an empty workbook
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DemoSheet";

                // ------------------------------------------------------------
                // 2. Set column width in pixels BEFORE inserting any data.
                //    Column index is zero‑based (0 = column A).
                // ------------------------------------------------------------
                int targetColumn = 0;   // Column A
                int pixelWidth = 150;   // Desired width in pixels
                sheet.Cells.SetColumnWidthPixel(targetColumn, pixelWidth);

                // ------------------------------------------------------------
                // 3. Populate numeric data into the same column.
                // ------------------------------------------------------------
                double[] numbers = { 123, 4567, 89012, 345678, 9012345 };
                for (int row = 0; row < numbers.Length; row++)
                {
                    // Cells[row, column] – zero based indexes
                    sheet.Cells[row, targetColumn].PutValue(numbers[row]);
                }

                // ------------------------------------------------------------
                // 4. Ensure the output directory exists.
                // ------------------------------------------------------------
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // ------------------------------------------------------------
                // 5. Save the workbook to disk.
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
            }
        }
    }
}
