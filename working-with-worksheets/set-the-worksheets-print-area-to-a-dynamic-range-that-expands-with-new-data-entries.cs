using System;
using Aspose.Cells;

namespace DynamicPrintAreaDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Initialize a new workbook
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Data";

            // Add header row
            sheet.Cells["A1"].PutValue("Item");
            sheet.Cells["B1"].PutValue("Quantity");
            sheet.Cells["C1"].PutValue("Price");

            // Initial print area (header only)
            UpdatePrintArea(sheet);

            // Simulate adding data rows dynamically
            for (int i = 2; i <= 10; i++)
            {
                // Populate some sample data
                sheet.Cells[$"A{i}"].PutValue($"Product {i - 1}");
                sheet.Cells[$"B{i}"].PutValue(i * 10);
                sheet.Cells[$"C{i}"].PutValue(Math.Round(5.5 + i * 0.75, 2));

                // After each insertion, recalculate the print area so it expands automatically
                UpdatePrintArea(sheet);
            }

            // Save the workbook
            string outputPath = "DynamicPrintAreaDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to {outputPath}");
        }

        /// <summary>
        /// Updates the worksheet's print area to cover all used cells.
        /// </summary>
        /// <param name="sheet">The worksheet whose print area should be updated.</param>
        private static void UpdatePrintArea(Worksheet sheet)
        {
            // Determine the last used row and column (zero‑based indexes)
            int lastRow = sheet.Cells.MaxDataRow;      // e.g., 9 for rows 1‑10
            int lastCol = sheet.Cells.MaxDataColumn;   // e.g., 2 for columns A‑C

            // Convert indexes to Excel cell name (e.g., "C10")
            string endCellName = CellsHelper.CellIndexToName(lastRow, lastCol);

            // Build the print area string (always start from A1)
            string printArea = $"A1:{endCellName}";

            // Apply the print area to the worksheet
            sheet.PageSetup.PrintArea = printArea;

            // Optional: inform the user (can be removed in production)
            Console.WriteLine($"Print area set to {printArea}");
        }
    }
}