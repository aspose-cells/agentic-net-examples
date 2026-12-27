using System;
using System.IO;
using Aspose.Cells;

namespace ColumnWidthAndFreezeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting workbook will be saved
            string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "ColumnWidthFreezeDemo.xlsx");

            try
            {
                // Create a new workbook (default format is XLSX)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // -------------------------------------------------
                // 1. Set specific column widths for the first three columns (A, B, C)
                // -------------------------------------------------
                // Column indices are zero‑based: 0 = A, 1 = B, 2 = C
                // Width is measured in characters of the default font
                worksheet.Cells.SetColumnWidth(0, 25.0); // Column A = 25 characters
                worksheet.Cells.SetColumnWidth(1, 15.0); // Column B = 15 characters
                worksheet.Cells.SetColumnWidth(2, 30.0); // Column C = 30 characters

                // Optional: put some sample data so you can see the widths when opening the file
                worksheet.Cells["A1"].PutValue("Header A");
                worksheet.Cells["B1"].PutValue("Header B");
                worksheet.Cells["C1"].PutValue("Header C");
                worksheet.Cells["A2"].PutValue("Data A1");
                worksheet.Cells["B2"].PutValue("Data B1");
                worksheet.Cells["C2"].PutValue("Data C1");

                // -------------------------------------------------
                // 2. Freeze the first three columns (A‑C) so their custom widths stay visible while scrolling
                // -------------------------------------------------
                // FreezePanes(row, column, freezedRows, freezedColumns)
                //   row = 0 (no rows frozen)
                //   column = 3 (freeze starts at column D, index 3)
                //   freezedRows = 0
                //   freezedColumns = 3 (freeze three columns)
                worksheet.FreezePanes(0, 3, 0, 3);

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook successfully created and saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors; do not hide failures
                Console.Error.WriteLine("An error occurred while creating the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}