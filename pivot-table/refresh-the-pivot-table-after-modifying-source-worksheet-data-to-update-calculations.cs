// Title: Refresh Pivot Tables After Updating Source Cells with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# refresh pivot table after modifying source worksheet values | programmatically update pivot cache and recalculate data using Aspose.Cells .NET | how to refresh all pivot tables in a workbook after changing cell B2 with Aspose.Cells | C# example for recalculating Excel pivot tables after editing source data | Aspose.Cells .NET code to refresh pivot tables and recalculate workbook formulas
// Tags: refresh pivot cache Aspose.Cells C# | calculate pivot table data Aspose.Cells | update source cell then refresh pivot Aspose.Cells | recalculate workbook formulas Aspose.Cells | iterate pivot tables collection .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The sample loads an Excel workbook, increments the value in cell B2, then loops through each pivot table on the first worksheet, refreshing its cache and recalculating the pivot data. It optionally recalculates all workbook formulas before saving the modified workbook to the specified output file.
class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths.
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

        // Verify that the input file exists before attempting to load it.
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file \"{inputPath}\" not found.");
            return;
        }

        // Load the workbook.
        Workbook workbook;
        try
        {
            workbook = new Workbook(inputPath);
            Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error loading workbook \"{inputPath}\": {ex.Message}");
            return;
        }

        // Assume the first worksheet contains the source data and the pivot table.
        Worksheet sourceSheet = workbook.Worksheets[0];
        Cells cells = sourceSheet.Cells;

        // -----------------------------------------------------------------
        // 1. Modify source data (example: increase the value in B2 by 10).
        // -----------------------------------------------------------------
        try
        {
            Cell sourceCell = cells["B2"];
            double oldValue = sourceCell.Value is double d ? d : 0.0;
            double newValue = oldValue + 10.0;
            sourceCell.PutValue(newValue);
            Console.WriteLine($"Source cell B2 changed from {oldValue} to {newValue}.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error modifying source data: {ex.Message}");
            // Continue – the pivot refresh will still be attempted.
        }

        // -----------------------------------------------------------------
        // 2. Refresh each pivot table on the worksheet.
        // -----------------------------------------------------------------
        PivotTableCollection pivotTables = sourceSheet.PivotTables;
        if (pivotTables.Count == 0)
        {
            Console.WriteLine("No pivot tables found on the first worksheet.");
        }
        else
        {
            foreach (PivotTable pivot in pivotTables)
            {
                try
                {
                    // Refresh the pivot cache from the modified source data.
                    pivot.PivotCache.Refresh();

                    // Recalculate the pivot table and write results back to the sheet.
                    pivot.CalculateData();

                    Console.WriteLine($"Pivot table \"{pivot.Name}\" refreshed and calculated.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to refresh pivot table \"{pivot.Name}\": {ex.Message}");
                }
            }
        }

        // -----------------------------------------------------------------
        // 3. Recalculate any workbook formulas (optional but safe).
        // -----------------------------------------------------------------
        try
        {
            workbook.CalculateFormula();
            Console.WriteLine("Workbook formulas recalculated.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during formula calculation: {ex.Message}");
        }

        // -----------------------------------------------------------------
        // 4. Save the updated workbook.
        // -----------------------------------------------------------------
        try
        {
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving workbook to \"{outputPath}\": {ex.Message}");
        }
    }
}
