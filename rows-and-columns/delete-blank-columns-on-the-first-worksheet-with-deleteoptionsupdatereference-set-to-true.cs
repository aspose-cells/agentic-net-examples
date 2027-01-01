// Title: C# example: Delete blank columns from the first worksheet and update references using Aspose.Cells DeleteColumns (UpdateReference = true)
// Common Searches: How to remove empty columns from the first sheet in an Excel file using Aspose.Cells C# while keeping formulas updated | Aspose.Cells C# delete blank columns with UpdateReference set to true | Iterate through columns and delete blank ones without breaking cross‑sheet references in a .xlsx workbook using Aspose.Cells | C# code to detect blank columns with Cells.IsBlankColumn and delete them in Aspose.Cells | Delete columns in the first worksheet and adjust formula references with Aspose.Cells .NET
// Tags: aspocells deletecolumns updatereference | cells.isblankcolumn check blank column | remove empty columns first worksheet aspocells | preserve formulas after column deletion aspocells | csharp excel column cleanup aspocells

using System;
using System.IO;
using Aspose.Cells;

// The sample loads an input.xlsx workbook, accesses the first worksheet, and scans columns from the last used index down to zero. Using Cells.IsBlankColumn it identifies completely empty columns and removes each with Cells.DeleteColumns(col, 1, true) to update all formula references across the workbook. The modified workbook is saved as output.xlsx, with error handling for load and save operations.
class Program
{
    static void Main(string[] args)
    {
        // Input and output file paths
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        // Verify that the input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file \"{inputPath}\" not found.");
            return;
        }

        // Load the workbook
        Workbook workbook;
        try
        {
            workbook = new Workbook(inputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
            return;
        }

        // Get the first worksheet
        Worksheet sheet = workbook.Worksheets[0];
        Cells cells = sheet.Cells;

        // Determine the total number of columns (0‑based index of the last used column)
        int lastCol = cells.MaxColumn; // MaxColumn returns the zero‑based index of the last column that contains data

        // If the sheet is completely empty, nothing to delete
        if (lastCol < 0)
        {
            Console.WriteLine("Worksheet is empty. No columns to process.");
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
            return;
        }

        // Iterate from the last column to the first to avoid shifting indexes after deletions
        for (int col = lastCol; col >= 0; col--)
        {
            // Check if the entire column is blank using Cells.IsBlankColumn
            bool isBlank = cells.IsBlankColumn(col);

            if (isBlank)
            {
                try
                {
                    // Delete the blank column and update references in other worksheets
                    cells.DeleteColumns(col, 1, true);
                    Console.WriteLine($"Deleted blank column {CellsHelper.ColumnIndexToName(col)} and updated references.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to delete column {CellsHelper.ColumnIndexToName(col)}: {ex.Message}");
                }
            }
        }

        // Save the modified workbook
        try
        {
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}
