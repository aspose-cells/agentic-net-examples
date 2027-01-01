// Title: Delete a column in an Aspose.Cells workbook and recalculate remaining formulas using Workbook.CalculateFormula (C#)
// Common Searches: Aspose.Cells C# delete a column and recalculate formulas | How to refresh formulas after removing a column with Workbook.CalculateFormula | Programmatically adjust Excel formulas after column deletion using Aspose.Cells | C# example for deleting worksheet column and updating formulas in Aspose.Cells
// Tags: delete column workbook.calculateformula aspose.cells | adjust formulas after column removal c# | recalculate workbook formulas aspose.cells | column deletion formula update aspose.cells | excel column delete recalc aspnet

using System;
using Aspose.Cells;

namespace DeleteColumnAndRecalculate
{
    // This C# example creates a workbook, adds sample data with total formulas, calculates them, deletes the Quantity column, calls Workbook.CalculateFormula to refresh all formulas, and then outputs the updated totals and their adjusted formulas.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // 2. Populate sample data
                // Header row
                cells["A1"].PutValue("Item");
                cells["B1"].PutValue("Quantity");
                cells["C1"].PutValue("Unit Price");
                cells["D1"].PutValue("Total");

                // Data rows
                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(5);
                cells["C2"].PutValue(1.2);

                cells["A3"].PutValue("Banana");
                cells["B3"].PutValue(8);
                cells["C3"].PutValue(0.8);

                // Formula that uses Quantity (B) and Unit Price (C)
                cells["D2"].Formula = "=B2*C2";
                cells["D3"].Formula = "=B3*C3";

                // 3. Calculate formulas before any column deletion (optional, just to show initial state)
                workbook.CalculateFormula();

                Console.WriteLine("Before deleting column:");
                PrintTotals(cells, 2, 3);

                // 4. Delete the Quantity column (column B, zero‑based index 1)
                // After deletion, Unit Price moves to column B and the formula should adjust automatically.
                cells.DeleteColumn(1);

                // 5. Recalculate all formulas after column deletion
                workbook.CalculateFormula();

                Console.WriteLine("\nAfter deleting column:");
                // Now the Total column is still column D (index 3) but its formula should have been updated to use the new column positions.
                PrintTotals(cells, 2, 3);
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error: " + ex.Message);
            }
        }

        static void PrintTotals(Cells cells, int startRow, int endRow)
        {
            for (int row = startRow; row <= endRow; row++)
            {
                // Column D (index 3) holds the total after the original layout.
                // After column deletion the formula is automatically adjusted, so we still read from column D.
                Cell totalCell = cells[row, 3];
                Console.WriteLine($"Row {row}: Total = {totalCell.Value}");
                Console.WriteLine($"   Formula after recalculation: {totalCell.Formula}");
            }
        }
    }
}
