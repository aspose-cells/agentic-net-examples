// Title: Adding multiple cells to the Watch Window in a loop with Aspose.Cells for .NET
// Common Searches: asp.net add cell watches in a loop with Aspose.Cells | c# example for adding multiple worksheet watches for formulas | how to monitor a range of formulas using Aspose.Cells watch window | batch add B2:B11 cell watches programmatically Aspose.Cells | calculate workbook after adding cell watches Aspose.Cells C# | watch window automation for formula evaluation Aspose.Cells
// Tags: batch cell watch addition Aspose.Cells | watch window automation C# | formula range monitoring Aspose.Cells | CellWatches.Add loop usage | force formula calculation Aspose.Cells

using System;
using Aspose.Cells;

namespace WatchWindowDemo
{
    // The sample creates a new workbook, writes the formula =ROW()*2 into cells B2 through B11, adds each cell to the worksheet's Watch Window inside a for‑loop, forces formula calculation, and saves the file as WatchWindowDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Formulas";

                // Define a range where we will place formulas (B2:B11)
                int startRow = 1; // zero‑based index for row 2
                int endRow = 10;  // zero‑based index for row 11
                int column = 1;   // zero‑based index for column B

                Console.WriteLine("Adding formulas and watch entries...");

                for (int row = startRow; row <= endRow; row++)
                {
                    // Build the cell name (e.g., B2, B3, ...)
                    string cellName = CellsHelper.CellIndexToName(row, column);

                    // Put a simple formula that depends on the row number
                    // Example: =ROW()*2  (ROW() returns the 1‑based row number)
                    sheet.Cells[cellName].Formula = $"=ROW()*2";

                    // Add the cell to the Watch Window
                    int watchIndex = sheet.CellWatches.Add(cellName);
                    CellWatch watch = sheet.CellWatches[watchIndex];

                    // Output information about the added watch
                    Console.WriteLine($"Watch added - Index: {watchIndex}, Cell: {watch.CellName}, Row: {watch.Row}, Column: {watch.Column}");
                }

                // Force calculation so that watch values are up‑to‑date
                workbook.CalculateFormula();

                // Save the workbook to a file
                string outputPath = "WatchWindowDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
