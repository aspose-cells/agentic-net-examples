// Title: Check that a SUM formula range updates automatically after deleting a row using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# update SUM range after deleting a worksheet row | How to recalculate formulas after removing rows with Aspose.Cells .NET | Verify formula reference changes when rows are deleted in an Excel file using Aspose.Cells
// Tags: Aspose.Cells row deletion adjust formulas | C# workbook.CalculateFormula post‑deletion | Excel XLSX dynamic range update using Aspose.Cells | Automatic formula update after row removal .NET | Maintain accurate calculations after deleting rows

using System;
using Aspose.Cells;

namespace FormulaReferenceUpdateDemo
{
    // Creates a workbook with items and quantities, adds a SUM formula over B2:B4, calculates and displays results, deletes the third data row, recalculates to confirm the formula range adjusts, prints the updated values, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Populate sample data
            // Header
            cells["A1"].PutValue("Item");
            cells["B1"].PutValue("Quantity");

            // Data rows
            cells["A2"].PutValue("Apple");
            cells["B2"].PutValue(10);

            cells["A3"].PutValue("Banana");
            cells["B3"].PutValue(20);

            cells["A4"].PutValue("Cherry");
            cells["B4"].PutValue(30);

            // Formula that sums the Quantity column (B2:B4)
            Cell sumCell = cells["B5"];
            sumCell.Formula = "=SUM(B2:B4)";

            // Calculate initial formulas
            workbook.CalculateFormula();

            Console.WriteLine("=== Before Deleting Row ===");
            PrintWorksheetState(cells, sumCell);

            // Delete the third data row (originally row 3, i.e., B3)
            // Cells are zero‑based, so row index 2 corresponds to Excel row 3
            cells.DeleteRows(2, 1); // Delete one row starting at index 2

            // Recalculate formulas after deletion
            workbook.CalculateFormula();

            Console.WriteLine("\n=== After Deleting Row ===");
            PrintWorksheetState(cells, sumCell);

            // Save the workbook for manual inspection (optional)
            try
            {
                workbook.Save("FormulaReferenceUpdateDemo.xlsx", SaveFormat.Xlsx);
                Console.WriteLine("\nWorkbook saved as 'FormulaReferenceUpdateDemo.xlsx'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("\nFailed to save workbook: " + ex.Message);
            }
        }

        private static void PrintWorksheetState(Cells cells, Cell formulaCell)
        {
            // Print data rows (starting from row 2 until an empty cell in column A)
            Console.WriteLine("Data rows (Column A / Column B):");
            int row = 1; // Excel row 2 (zero‑based index 1)
            while (!string.IsNullOrEmpty(cells[row, 0].StringValue))
            {
                Console.WriteLine($"Row {row + 1}: {cells[row, 0].StringValue} = {cells[row, 1].IntValue}");
                row++;
            }

            // Print formula and its evaluated value
            Console.WriteLine($"Formula in {formulaCell.Name}: {formulaCell.Formula}");
            Console.WriteLine($"Evaluated value: {formulaCell.DoubleValue}");
        }
    }
}
