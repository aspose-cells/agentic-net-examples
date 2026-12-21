// Title: How to refresh every PivotTable in an Excel workbook sequentially with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells refresh all pivot tables in a workbook | Iterate worksheets and refresh pivot tables using Aspose.Cells .NET | Update pivot table data cache and recalculate with Aspose.Cells C# | Save workbook after refreshing pivot tables with Aspose.Cells | Command line tool to refresh pivot tables in Excel using Aspose.Cells
// Tags: Aspose.Cells pivot table refresh | C# update pivot data cache | Worksheet iteration Aspose.Cells | Recalculate pivot tables .NET | Save Excel file after pivot update

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace RefreshAllPivotTables
{
    // A C# console program that loads an Excel file with Aspose.Cells, iterates through each worksheet, refreshes the data cache of every PivotTable using RefreshData() and recalculates it with CalculateData(), then saves the workbook to the original or a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args == null || args.Length == 0)
            {
                Console.WriteLine("Error: No input file specified.");
                Console.WriteLine("Usage: RefreshAllPivotTables.exe <input.xlsx> [output.xlsx]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1 ? args[1] : inputPath;

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Access the collection of pivot tables on the current worksheet
                    PivotTableCollection pivots = sheet.PivotTables;

                    // If there are no pivot tables, continue to next sheet
                    if (pivots == null || pivots.Count == 0)
                        continue;

                    Console.WriteLine($"Processing worksheet \"{sheet.Name}\" with {pivots.Count} pivot table(s).");

                    // Refresh each pivot table sequentially
                    for (int i = 0; i < pivots.Count; i++)
                    {
                        PivotTable pivot = pivots[i];

                        // Optional: ensure compatibility mode does not truncate data
                        // pivot.IsExcel2003Compatible = false;

                        // Refresh the underlying data cache
                        pivot.RefreshData();

                        // Recalculate the pivot table based on the refreshed cache
                        pivot.CalculateData();

                        Console.WriteLine($"  PivotTable \"{pivot.Name}\" refreshed.");
                    }
                }

                // Save the workbook (overwrite or new file)
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
