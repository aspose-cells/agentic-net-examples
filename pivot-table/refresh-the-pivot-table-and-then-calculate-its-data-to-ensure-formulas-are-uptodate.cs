// Title: Refresh and calculate pivot tables in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# example for refreshing all pivot tables and updating their data using Aspose.Cells | How to recalculate pivot table results after source data changes with Aspose.Cells .NET | Aspose.Cells code to refresh pivot tables and run workbook calculations in a .xlsx file | Programmatically update pivot tables and recalculate formulas in Excel via Aspose.Cells C# | Refresh pivot tables and calculate data in an Excel workbook using Aspose.Cells library
// Tags: pivot cache refresh Aspose.Cells | calculate pivot data Aspose.Cells | recalculate workbook formulas C# | enumerate worksheets with pivot tables .NET | programmatic pivot table update Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The sample loads an Excel workbook, loops through each worksheet containing pivot tables, refreshes each pivot's data cache, calculates the pivot data into worksheet cells, recalculates all regular formulas, and saves the updated file, with error handling for missing files and exceptions.
class Program
{
    static void Main()
    {
        // Paths to the input and output Excel files.
        const string inputPath = "PivotData.xlsx";
        const string outputPath = "PivotData_Updated.xlsx";

        // Verify that the input file exists.
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file not found at '{inputPath}'.");
            return;
        }

        try
        {
            // Load the workbook from the input file.
            Workbook workbook = new Workbook(inputPath);

            // Iterate through all worksheets that contain pivot tables.
            bool pivotFound = false;
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                if (sheet.PivotTables.Count == 0)
                    continue;

                pivotFound = true;
                foreach (PivotTable pivot in sheet.PivotTables)
                {
                    // Refresh the pivot cache from its data source.
                    pivot.RefreshData();

                    // Calculate the pivot data into the worksheet cells.
                    pivot.CalculateData();

                    Console.WriteLine($"Pivot table '{pivot.Name}' refreshed and calculated.");
                }
            }

            if (!pivotFound)
            {
                Console.WriteLine("No pivot tables were found in the workbook.");
                return;
            }

            // Recalculate all regular formulas in the workbook to keep them up‑to‑date.
            workbook.CalculateFormula();

            // Save the updated workbook.
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Output any unexpected errors.
            Console.WriteLine($"An exception occurred: {ex.Message}");
        }
    }
}
