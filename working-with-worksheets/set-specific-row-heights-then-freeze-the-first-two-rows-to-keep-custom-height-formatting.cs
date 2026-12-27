using System;
using System.IO;
using Aspose.Cells;

namespace RowHeightAndFreezeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the input Excel file (if you have one). If the file does not exist,
                // a new workbook will be created.
                string inputPath = "Input.xlsx";
                Workbook workbook;

                if (File.Exists(inputPath))
                {
                    // Load existing workbook
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    // Create a new workbook with a single worksheet
                    workbook = new Workbook();
                    Console.WriteLine("Created a new workbook because the input file was not found.");
                }

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DemoSheet";

                // -------------------------------------------------
                // 1. Set specific row heights for the first two rows
                // -------------------------------------------------
                // Row indexes are zero‑based.
                // Example heights: Row 1 = 30 points, Row 2 = 45 points.
                int firstRowIndex = 0;
                int secondRowIndex = 1;
                double firstRowHeight = 30.0;   // points
                double secondRowHeight = 45.0;  // points

                // Using the Cells API to set row heights
                sheet.Cells.SetRowHeight(firstRowIndex, firstRowHeight);
                sheet.Cells.SetRowHeight(secondRowIndex, secondRowHeight);
                Console.WriteLine($"Set row {firstRowIndex + 1} height to {firstRowHeight} points.");
                Console.WriteLine($"Set row {secondRowIndex + 1} height to {secondRowHeight} points.");

                // -------------------------------------------------
                // 2. Freeze the first two rows
                // -------------------------------------------------
                // FreezePanes(row, column, freezedRows, freezedColumns)
                // Row index where the split occurs (third row = index 2)
                // No column split, so column = 0.
                // Freeze the first two rows (freezedRows = 2) and no columns (freezedColumns = 0).
                sheet.FreezePanes(2, 0, 2, 0);
                Console.WriteLine("Frozen the first 2 rows.");

                // -------------------------------------------------
                // 3. Optional: Add some data to visualize the effect
                // -------------------------------------------------
                sheet.Cells["A1"].PutValue("Header 1");
                sheet.Cells["B1"].PutValue("Header 2");
                sheet.Cells["A2"].PutValue("SubHeader 1");
                sheet.Cells["B2"].PutValue("SubHeader 2");
                for (int i = 3; i < 20; i++)
                {
                    sheet.Cells[i, 0].PutValue($"Row {i + 1} Col A");
                    sheet.Cells[i, 1].PutValue($"Row {i + 1} Col B");
                }

                // -------------------------------------------------
                // 4. Save the workbook
                // -------------------------------------------------
                string outputPath = "RowHeightAndFreezeDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}