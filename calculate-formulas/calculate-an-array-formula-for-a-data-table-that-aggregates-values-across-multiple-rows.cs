// Title: Calculate total revenue using a SUMPRODUCT array‑style formula in an Aspose.Cells workbook with C#
// Common Searches: how to set a SUMPRODUCT formula in Aspose.Cells C# to calculate revenue | using Aspose.Cells .NET to compute total sales from quantity and price columns | programmatically add and evaluate array‑like formulas in an Excel file with Aspose.Cells | C# code example for summing product of two ranges in Aspose.Cells workbook | Aspose.Cells calculate formula after populating worksheet data C#
// Tags: SUMPRODUCT array formula Aspose.Cells C# | total revenue calculation Aspose.Cells .NET | populate worksheet rows programmatically C# | evaluate workbook formulas Aspose.Cells | save Excel workbook Aspose.Cells C#

using System;
using Aspose.Cells;

namespace ArrayFormulaDemo
{
    // The example creates a new workbook, fills columns A‑C with items, quantities, and prices, inserts a SUMPRODUCT formula in D2 to compute total revenue, forces formula calculation, reads the result, and saves the file as an .xlsx document using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate sample data
                cells["A1"].PutValue("Item");
                cells["B1"].PutValue("Quantity");
                cells["C1"].PutValue("Price");

                string[] items = { "Apple", "Banana", "Cherry", "Date", "Elderberry" };
                int[] quantities = { 10, 20, 15, 5, 12 };
                double[] prices = { 0.5, 0.3, 0.8, 1.2, 0.9 };

                for (int i = 0; i < items.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2
                    cells[$"A{row}"].PutValue(items[i]);
                    cells[$"B{row}"].PutValue(quantities[i]);
                    cells[$"C{row}"].PutValue(prices[i]);
                }

                // Use SUMPRODUCT (regular formula) to calculate total revenue
                // This avoids the need for the unavailable FormulaArray property
                cells["D2"].Formula = "=SUMPRODUCT(B2:B6, C2:C6)";

                // Calculate all formulas in the workbook
                workbook.CalculateFormula();

                // Retrieve and display the result
                double totalRevenue = cells["D2"].DoubleValue;
                Console.WriteLine($"Total Revenue (calculated by formula): {totalRevenue}");

                // Save the workbook
                string outputPath = "ArrayFormulaDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
