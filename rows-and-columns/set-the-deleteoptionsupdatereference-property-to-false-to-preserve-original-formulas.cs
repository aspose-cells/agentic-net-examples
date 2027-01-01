// Title: How to preserve original Excel formulas when deleting rows with Aspose.Cells DeleteOptions.UpdateReference set to false in C#
// Common Searches: C# Aspose.Cells delete row without updating formula references | Set DeleteOptions.UpdateReference false to keep formulas unchanged in .NET | Aspose.Cells preserve SUM range after removing a row in Excel workbook | Disable automatic formula reference adjustment when deleting rows using Aspose.Cells | Example of using DeleteOptions to delete rows while keeping original formulas in C#
// Tags: DeleteOptions.UpdateReference false | preserve formulas after row deletion | Aspose.Cells row removal without reference update | C# Excel formula reference handling | disable formula adjustment on delete

using System;
using Aspose.Cells;

namespace DeleteOptionsDemo
{
    // Demonstrates creating an Excel workbook with formulas, then deleting a row using DeleteOptions with UpdateReference set to false so that existing formulas retain their original references, followed by recalculation and saving the file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output file
            const string outputPath = "PreserveFormulasAfterDelete.xlsx";

            // ------------------------------------------------------------
            // 1. Create a workbook and populate it with sample data.
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Header
            cells["A1"].PutValue("Item");
            cells["B1"].PutValue("Quantity");
            cells["C1"].PutValue("Price");
            cells["D1"].PutValue("Total");

            // Row that will be deleted later (row 2)
            cells["A2"].PutValue("Apple");
            cells["B2"].PutValue(10);
            cells["C2"].PutValue(0.5);
            // Total = Quantity * Price
            cells["D2"].Formula = "=B2*C2";

            // Row that will stay (row 3)
            cells["A3"].PutValue("Banana");
            cells["B3"].PutValue(5);
            cells["C3"].PutValue(0.3);
            cells["D3"].Formula = "=B3*C3";

            // Summary row (row 4) that references the row to be deleted
            cells["A4"].PutValue("Grand Total");
            // Sum of totals (including the row that will be deleted)
            cells["D4"].Formula = "=SUM(D2:D3)";

            // ------------------------------------------------------------
            // 2. Calculate formulas before deletion (optional, just for demo)
            // ------------------------------------------------------------
            workbook.CalculateFormula();

            Console.WriteLine("Before deletion:");
            Console.WriteLine($"D2 (to be deleted) = {cells["D2"].StringValue}");
            Console.WriteLine($"D3 (kept)          = {cells["D3"].StringValue}");
            Console.WriteLine($"D4 (sum)           = {cells["D4"].StringValue}");

            // ------------------------------------------------------------
            // 3. Delete the second row (index 1) but preserve original formulas.
            //    By default, Aspose.Cells updates references when rows/columns
            //    are removed. Setting DeleteOptions.UpdateReference to false
            //    disables that behaviour.
            // ------------------------------------------------------------
            DeleteOptions deleteOptions = new DeleteOptions();
            deleteOptions.UpdateReference = false; // Preserve original formulas

            // Delete 1 row starting at index 1 (the row with Apple)
            sheet.Cells.DeleteRows(1, 1, deleteOptions);

            // ------------------------------------------------------------
            // 4. Re‑calculate formulas after deletion.
            // ------------------------------------------------------------
            workbook.CalculateFormula();

            Console.WriteLine("\nAfter deletion (UpdateReference = false):");
            // D2 now refers to the former D3 because rows shifted up,
            // but the formula in D4 still points to the original range D2:D3.
            Console.WriteLine($"D2 (was D3) = {cells["D2"].StringValue}");
            Console.WriteLine($"D4 (sum)    = {cells["D4"].StringValue}");

            // ------------------------------------------------------------
            // 5. Save the workbook to verify the result.
            // ------------------------------------------------------------
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"\nWorkbook saved to '{outputPath}'.");
        }
    }
}
