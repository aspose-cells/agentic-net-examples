using System;
using Aspose.Cells;

namespace FreezeRowsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Load an existing workbook if a valid file path is supplied, otherwise create a new one.
                Workbook workbook;
                if (args.Length > 0 && System.IO.File.Exists(args[0]))
                {
                    workbook = new Workbook(args[0]);
                    Console.WriteLine($"Loaded workbook from \"{args[0]}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Console.WriteLine("Created a new workbook.");
                }

                // Access the first worksheet.
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Sheet1";

                // Add some sample data so the effect of freezing can be observed.
                sheet.Cells["A1"].PutValue("Header 1");
                sheet.Cells["B1"].PutValue("Header 2");
                sheet.Cells["A2"].PutValue("Row 2 data");
                sheet.Cells["A3"].PutValue("Row 3 data");
                sheet.Cells["A4"].PutValue("Row 4 data");
                sheet.Cells["A5"].PutValue("Row 5 data");

                // Freeze the top three rows.
                // Parameters: row index, column index, number of frozen rows, number of frozen columns.
                // Row index 3 means the split occurs just above row 4 (0‑based indexing).
                // Column index 0 means no column split.
                // Freeze 3 rows, 0 columns.
                sheet.FreezePanes(3, 0, 3, 0);
                Console.WriteLine("Top three rows have been frozen.");

                // Save the workbook.
                string outputPath = "FrozenRowsDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}