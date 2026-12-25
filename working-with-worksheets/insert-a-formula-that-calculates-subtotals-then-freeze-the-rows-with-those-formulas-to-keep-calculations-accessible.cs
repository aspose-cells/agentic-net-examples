using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsSubtotalAndFreeze
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "SalesData";

                // -----------------------------------------------------------------
                // 2. Populate sample data
                // -----------------------------------------------------------------
                // Header
                sheet.Cells["A1"].PutValue("Region");
                sheet.Cells["B1"].PutValue("Sales");

                // Data rows (10 rows)
                string[] regions = { "North", "South", "East", "West", "North", "South", "East", "West", "North", "South" };
                double[] sales =   { 1200, 1500, 1100, 1300, 1250, 1600, 1150, 1350, 1220, 1580 };

                for (int i = 0; i < regions.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2 (1‑based)
                    sheet.Cells[row, 0].PutValue(regions[i]);   // Column A
                    sheet.Cells[row, 1].PutValue(sales[i]);     // Column B
                }

                // -----------------------------------------------------------------
                // 3. Insert Subtotal rows using the built‑in Subtotal method
                // -----------------------------------------------------------------
                // Define the area that contains the data (including header)
                CellArea dataArea = CellArea.CreateCellArea("A1", $"B{regions.Length + 1}");

                // Group by the first column (Region) and calculate SUM on the second column (Sales)
                sheet.Cells.Subtotal(dataArea, 0, ConsolidationFunction.Sum, new int[] { 1 });

                // Determine the last used row after subtotals are added
                int lastRow = sheet.Cells.MaxDataRow;

                // -----------------------------------------------------------------
                // 4. Freeze the rows that contain the subtotal formulas
                // -----------------------------------------------------------------
                // Freeze the top 3 rows (header + first data row + first subtotal) as an example
                int rowsToFreeze = 3;
                // FreezePanes(row, column, freezedRows, freezedColumns)
                sheet.FreezePanes(rowsToFreeze, 0, rowsToFreeze, 0);

                // -----------------------------------------------------------------
                // 5. Save the workbook
                // -----------------------------------------------------------------
                string outputPath = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.Desktop),
                    "SubtotalAndFreezeDemo.xlsx");

                // Ensure the directory exists (Desktop always exists, but guard anyway)
                string? outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
                Console.WriteLine($"Total rows (including subtotals): {lastRow + 1}");
                Console.WriteLine($"Rows frozen: {rowsToFreeze}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}