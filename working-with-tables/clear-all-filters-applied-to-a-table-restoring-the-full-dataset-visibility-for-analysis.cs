using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace ClearTableFiltersDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            string inputPath = "TableWithFilters.xlsx";
            string outputPath = "TableFiltersCleared.xlsx";

            try
            {
                // Ensure the input file exists; if not, create a sample workbook with a table and filters
                if (!File.Exists(inputPath))
                {
                    CreateSampleWorkbookWithTableAndFilters(inputPath);
                    Console.WriteLine($"Sample workbook created at '{inputPath}'.");
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet sheet = workbook.Worksheets[0];

                // Verify that the worksheet contains at least one ListObject (table)
                if (sheet.ListObjects.Count == 0)
                {
                    Console.WriteLine("No tables (ListObjects) found in the worksheet. Nothing to clear.");
                }
                else
                {
                    // Clear filters for each table (ListObject) in the worksheet
                    foreach (ListObject table in sheet.ListObjects)
                    {
                        if (table.HasAutoFilter)
                        {
                            int columnCount = table.ListColumns.Count;
                            for (int col = 0; col < columnCount; col++)
                            {
                                // Remove any filter applied to the column
                                table.AutoFilter.RemoveFilter(col);
                            }
                        }
                    }

                    Console.WriteLine("All table filters have been cleared.");
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved without filters to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a sample workbook containing a table with some filters applied.
        /// This helper is used only when the expected input file does not exist.
        /// </summary>
        private static void CreateSampleWorkbookWithTableAndFilters(string path)
        {
            // Create a new workbook and get the first worksheet
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "Data";

            // Populate sample data (header + rows)
            string[,] data = new string[,]
            {
                { "Category", "Product", "Quantity", "Price" },
                { "Fruit", "Apple", "120", "1.20" },
                { "Fruit", "Banana", "80", "0.80" },
                { "Vegetable", "Carrot", "150", "0.60" },
                { "Vegetable", "Broccoli", "60", "1.00" },
                { "Fruit", "Orange", "100", "1.10" }
            };

            for (int r = 0; r < data.GetLength(0); r++)
            {
                for (int c = 0; c < data.GetLength(1); c++)
                {
                    ws.Cells[r, c].PutValue(data[r, c]);
                }
            }

            // Add a ListObject (table) covering the data range
            int firstRow = 0, firstCol = 0;
            int lastRow = data.GetLength(0) - 1;
            int lastCol = data.GetLength(1) - 1;
            int tableIdx = ws.ListObjects.Add(firstRow, firstCol, lastRow, lastCol, true);
            ListObject table = ws.ListObjects[tableIdx];
            table.DisplayName = "SalesData";

            // Apply a simple filter: show only rows where Category = "Fruit"
            ws.AutoFilter.Range = $"{GetCellName(firstRow, firstCol)}:{GetCellName(lastRow, lastCol)}";
            ws.AutoFilter.Filter(0, "Fruit"); // column index 0 corresponds to "Category"

            // Save the sample workbook
            wb.Save(path, SaveFormat.Xlsx);
        }

        /// <summary>
        /// Converts zero‑based row and column indexes to an Excel cell address (e.g., 0,0 => "A1").
        /// </summary>
        private static string GetCellName(int row, int column)
        {
            const string letters = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
            string columnName = string.Empty;
            int dividend = column + 1;

            while (dividend > 0)
            {
                int modulo = (dividend - 1) % 26;
                columnName = letters[modulo] + columnName;
                dividend = (dividend - modulo) / 26;
            }

            // Excel rows are 1‑based
            return $"{columnName}{row + 1}";
        }
    }
}