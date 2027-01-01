// Title: Remove a watched cell from the Aspose.Cells Watch Window after formula calculation in C#
// Common Searches: Aspose.Cells remove cell watch after CalculateFormula C# | how to delete a cell from CellWatches list programmatically | C# example for clearing watched cells in Aspose.Cells workbook | watch window cleanup after formula evaluation using Aspose.Cells .NET | remove specific cell watch by index Aspose.Cells API
// Tags: CellWatches.RemoveAt method Aspose.Cells | watch window cleanup after CalculateFormula | programmatic removal of watched cells C# | Aspose.Cells formula evaluation watch management | remove cell watch by index .NET

using System;
using Aspose.Cells;

namespace AsposeCellsWatchWindowDemo
{
    // The example creates a workbook, adds cell B1 to the Watch Window with CellWatches.Add, forces formula calculation via CalculateFormula, then removes the watch using CellWatches.RemoveAt by its index, and finally saves the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            const string outputPath = "WatchWindowDemo.xlsx";

            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Demo";

            // ------------------------------------------------------------
            // 1. Prepare data and a formula that will be watched
            // ------------------------------------------------------------
            // Put some sample values
            sheet.Cells["A1"].PutValue(10);
            sheet.Cells["A2"].PutValue(20);
            // Put a formula that sums A1 and A2
            sheet.Cells["B1"].Formula = "=SUM(A1:A2)";

            // ------------------------------------------------------------
            // 2. Add the cell to the Watch Window
            // ------------------------------------------------------------
            // Watch the formula cell B1
            int watchIndex = sheet.CellWatches.Add("B1");
            Console.WriteLine($"Added watch for cell B1 at index {watchIndex}.");

            // ------------------------------------------------------------
            // 3. Force calculation of the workbook (evaluation of the watched cell)
            // ------------------------------------------------------------
            workbook.CalculateFormula();
            Console.WriteLine($"After calculation, B1 value = {sheet.Cells["B1"].StringValue}");

            // ------------------------------------------------------------
            // 4. Remove the cell from the Watch Window after evaluation
            // ------------------------------------------------------------
            // Verify that the watch still exists before removal
            if (watchIndex >= 0 && watchIndex < sheet.CellWatches.Count)
            {
                // Remove the watch by index
                sheet.CellWatches.RemoveAt(watchIndex);
                Console.WriteLine($"Removed watch for cell B1 at index {watchIndex}.");
            }
            else
            {
                Console.WriteLine("Watch index is out of range; cannot remove.");
            }

            // ------------------------------------------------------------
            // 5. Save the workbook to verify that the operation succeeded
            // ------------------------------------------------------------
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
    }
}
