using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotCutPasteDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            const string sourcePath = "input.xlsx";
            const string resultPath = "output.xlsx";

            // Verify that the source file exists
            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: Source file \"{sourcePath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(sourcePath);

                // Assume the pivot table is on the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Ensure there is at least one pivot table
                if (sheet.PivotTables.Count == 0)
                {
                    Console.WriteLine("Error: No pivot tables found on the first worksheet.");
                    return;
                }

                // Get the first pivot table
                PivotTable pivot = sheet.PivotTables[0];

                // Destination top‑left cell (row 20, column B) – zero‑based indices
                int destRow = 19;   // row 20
                int destColumn = 1; // column B

                // Move the pivot table to the new location
                // This operation preserves the live pivot structure.
                pivot.MoveTo(destRow, destColumn);
                Console.WriteLine($"Pivot table moved to row {destRow + 1}, column {destColumn + 1}.");

                // Save the modified workbook
                workbook.Save(resultPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved as \"{resultPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}