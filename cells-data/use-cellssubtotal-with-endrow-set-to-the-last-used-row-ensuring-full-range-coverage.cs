using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsSubtotalDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // Populate sample data
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Item");
                sheet.Cells["C1"].PutValue("Quantity");
                sheet.Cells["D1"].PutValue("Price");

                string[,] data = new string[,]
                {
                    { "Fruit", "Apple",  "10", "0.5" },
                    { "Fruit", "Banana", "15", "0.3" },
                    { "Fruit", "Orange", "12", "0.4" },
                    { "Vegetable", "Carrot", "20", "0.2" },
                    { "Vegetable", "Tomato", "25", "0.35" },
                    { "Vegetable", "Pepper", "18", "0.45" }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    int row = i + 2; // data starts at row 2 (index 1)
                    sheet.Cells[row, 0].PutValue(data[i, 0]); // Category
                    sheet.Cells[row, 1].PutValue(data[i, 1]); // Item
                    sheet.Cells[row, 2].PutValue(int.Parse(data[i, 2])); // Quantity
                    sheet.Cells[row, 3].PutValue(double.Parse(data[i, 3])); // Price
                }

                // Determine the last used row and column (zero‑based indexes)
                int lastRow = sheet.Cells.MaxDataRow;
                int lastColumn = sheet.Cells.MaxDataColumn;

                // Define the range for subtotal: from header row (0) to lastRow, columns 0‑3
                int startRow = 0;
                int endRow = lastRow;
                int startColumn = 0;
                int endColumn = lastColumn;

                // Subtotal settings
                int groupBy = 0; // group by the first column (Category)
                ConsolidationFunction function = ConsolidationFunction.Sum;
                int[] totalColumns = new int[] { 2, 3 }; // Quantity and Price

                // Create a CellArea representing the range
                CellArea area = CellArea.CreateCellArea(startRow, startColumn, endRow, endColumn);

                // Apply subtotal using the CellArea overload
                sheet.Cells.Subtotal(area, groupBy, function, totalColumns);

                // Auto‑fit columns for better visibility
                sheet.AutoFitColumns();

                // Save the workbook
                string outputPath = "SubtotalDemo.xlsx";

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}