using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsNumberFormatAndFreeze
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
                sheet.Name = "SalesData";

                // Populate header
                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Amount");

                // Sample data
                string[] items = { "Apple", "Banana", "Orange", "Grape" };
                double[] amounts = { 120.5, 85.75, 60.0, 150.25 };

                for (int i = 0; i < items.Length; i++)
                {
                    int row = i + 1; // Data starts at row 2 (index 1)
                    sheet.Cells[row, 0].PutValue(items[i]);   // Column A
                    sheet.Cells[row, 1].PutValue(amounts[i]); // Column B
                }

                // Add a total row just after the data
                int totalRowIndex = items.Length + 1; // zero‑based index
                sheet.Cells[totalRowIndex, 0].PutValue("Total:");
                // Formula to sum the Amount column
                sheet.Cells[totalRowIndex, 1].Formula = $"=SUM(B2:B{totalRowIndex})";

                // Apply a monetary number format to the Amount column (including total)
                Style moneyStyle = workbook.CreateStyle();
                moneyStyle.Custom = "$#,##0.00";

                // Create range for column B (from B2 down to the total row)
                Aspose.Cells.Range amountRange = sheet.Cells.CreateRange(1, 1, items.Length + 1, 1);
                amountRange.ApplyStyle(moneyStyle, new StyleFlag { NumberFormat = true });

                // Recalculate formulas so the total value is up‑to‑date
                workbook.CalculateFormula();

                // Freeze rows up to the total row (inclusive)
                int freezeRow = totalRowIndex + 1; // split position is one row after the last frozen row
                sheet.FreezePanes(freezeRow, 0, freezeRow, 0);

                // Save the workbook to a file in the current directory
                string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "SalesReport.xlsx");
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
                Console.WriteLine($"Rows 1‑{freezeRow} are frozen; monetary values are formatted as currency.");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors without suppressing them
                Console.Error.WriteLine("An error occurred while creating the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}