using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace AsposeCellsCustomTotalsRow
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // ------------------------------------------------------------
                // 1. Populate sample data with a header row
                // ------------------------------------------------------------
                cells["A1"].PutValue("Item");
                cells["B1"].PutValue("Quantity");
                cells["C1"].PutValue("Price");

                string[] items = { "Apple", "Banana", "Orange", "Grape", "Mango" };
                int[] quantities = { 10, 15, 8, 20, 12 };
                double[] prices = { 1.2, 0.8, 1.5, 2.0, 1.8 };

                for (int i = 0; i < items.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2 (1‑based)
                    cells[$"A{row}"].PutValue(items[i]);
                    cells[$"B{row}"].PutValue(quantities[i]);
                    cells[$"C{row}"].PutValue(prices[i]);
                }

                // ------------------------------------------------------------
                // 2. Convert the range into a Table (ListObject)
                // ------------------------------------------------------------
                int firstRow = 0;          // zero‑based index for row 1
                int firstColumn = 0;       // zero‑based index for column A
                int totalRows = items.Length + 1; // header + data rows
                int totalColumns = 3;      // A, B, C

                int tableIndex = worksheet.ListObjects.Add(
                    firstRow,
                    firstColumn,
                    firstRow + totalRows - 1,
                    firstColumn + totalColumns - 1,
                    true);

                ListObject table = worksheet.ListObjects[tableIndex];
                table.ShowTotals = true;   // Enable the totals row

                // ------------------------------------------------------------
                // 3. Set a custom formula in the totals row to calculate the average of the "Price" column
                // ------------------------------------------------------------
                // The totals row is placed immediately after the data rows
                int totalsRowIndex = firstRow + totalRows; // zero‑based
                int priceColumnIndex = 2; // column C (zero‑based)

                // Build the AVERAGE formula for the price column (e.g., AVERAGE(C2:C6))
                int dataStartRow = firstRow + 1; // first data row (zero‑based)
                int dataEndRow = firstRow + totalRows - 1; // last data row (zero‑based)
                string formula = $"AVERAGE(C{dataStartRow + 1}:C{dataEndRow + 1})";

                cells[totalsRowIndex, priceColumnIndex].Formula = formula;
                cells[totalsRowIndex, 0].PutValue("Average"); // label in the first column

                // ------------------------------------------------------------
                // 4. Recalculate formulas so the average value appears
                // ------------------------------------------------------------
                workbook.CalculateFormula();

                // ------------------------------------------------------------
                // 5. Save the workbook to verify the result
                // ------------------------------------------------------------
                string outputPath = "CustomTotalsRow_Average.xlsx";

                // Ensure the output directory exists (handle cases where only a file name is provided)
                string outputDir = Path.GetDirectoryName(outputPath);
                if (string.IsNullOrEmpty(outputDir))
                {
                    outputDir = Directory.GetCurrentDirectory();
                }

                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
                Console.WriteLine("The totals row now shows the average price calculated via a custom formula.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}