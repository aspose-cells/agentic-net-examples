// Title: How to keep Excel formulas correct after deleting a column using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# delete a column and automatically update formula references | Update Excel formula references after column removal with Aspose.Cells .NET | C# example for recalculating formulas after using Cells.DeleteColumns in Aspose.Cells | How to use Cells.DeleteColumns with updateReferences flag in Aspose.Cells | Verify formula integrity after column deletion in an Aspose.Cells workbook
// Tags: Aspose.Cells Cells.DeleteColumns updateReferences | C# adjust Excel formulas after column deletion | Aspose.Cells recalculate workbook formulas | Excel column removal formula reference update Aspose.Cells | Aspose.Cells verify formula integrity post deletion

using System;
using System.IO;
using Aspose.Cells;

namespace FormulaReferenceAfterColumnDeletion
{
    // The sample creates a workbook, adds data and formulas that multiply Quantity (column B) by UnitPrice (column C), calculates the results, then deletes column B using Cells.DeleteColumns with the updateReferences flag set to true. After deletion it recalculates the formulas, prints the updated formula strings and values, and saves the workbook before and after the column removal.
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
                // Column A: Item names
                // Column B: Quantity
                // Column C: Unit price
                cells["A1"].PutValue("Item");
                cells["B1"].PutValue("Quantity");
                cells["C1"].PutValue("UnitPrice");

                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(10);
                cells["C2"].PutValue(0.5);

                cells["A3"].PutValue("Banana");
                cells["B3"].PutValue(5);
                cells["C3"].PutValue(0.3);

                // Set formulas that reference the Quantity column (B)
                cells["D1"].PutValue("Total");
                cells["D2"].Formula = "=B2*C2";
                cells["D3"].Formula = "=B3*C3";

                // Calculate initial formulas
                workbook.CalculateFormula();

                Console.WriteLine("=== BEFORE DELETION ===");
                PrintCellInfo(cells, "D2");
                PrintCellInfo(cells, "D3");

                // Save the workbook before deletion (optional)
                string beforePath = "BeforeDeletion.xlsx";
                workbook.Save(beforePath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved before deletion: {beforePath}");

                // Delete the Quantity column (originally column B, index 1)
                // The third parameter 'true' updates references in other worksheets
                cells.DeleteColumns(1, 1, true);

                // Recalculate formulas after column deletion
                workbook.CalculateFormula();

                Console.WriteLine("\n=== AFTER DELETION ===");
                // After deletion, the original D column becomes C
                PrintCellInfo(cells, "C2");
                PrintCellInfo(cells, "C3");

                // Save the workbook after deletion for verification
                string afterPath = "AfterDeletion.xlsx";
                workbook.Save(afterPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved after deletion: {afterPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="cells">The Cells collection.</param>
        /// <param name="address">A1‑style address of the cell.</param>
        private static void PrintCellInfo(Cells cells, string address)
        {
            Cell cell = cells[address];
            Console.WriteLine($"Cell {address}:");
            Console.WriteLine($"  Formula : {cell.Formula}");
            Console.WriteLine($"  Value   : {cell.Value}");
        }
    }
}
