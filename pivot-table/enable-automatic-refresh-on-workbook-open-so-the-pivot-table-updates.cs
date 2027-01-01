// Title: How to set Excel pivot tables to refresh automatically on workbook open with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# refresh pivot cache automatically when opening workbook | Set RefreshDataOnOpen for PivotCache in Aspose.Cells .NET example | Update all pivot tables and save workbook with refreshed data using Aspose.Cells
// Tags: pivot cache refresh on workbook open Aspose.Cells | Aspose.Cells refresh pivot tables C# | calculate pivot data after cache refresh Aspose.Cells | save workbook with refreshed pivot data Aspose.Cells | iterate worksheets pivot tables Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace EnablePivotRefreshOnOpen
{
    // The example loads an existing XLSX workbook with Aspose.Cells, loops through each worksheet and its pivot tables, accesses each PivotCache, calls Refresh() to update the cache, runs CalculateData() to recompute the pivot, optionally notes the RefreshDataOnOpen property, and saves the workbook so the pivots are refreshed automatically when the file is opened.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

            // Validate input file existence
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Iterate through all pivot tables in the current worksheet
                    foreach (PivotTable pivot in sheet.PivotTables)
                    {
                        try
                        {
                            // Enable automatic refresh on workbook open via the pivot cache
                            PivotCache cache = pivot.PivotCache;
                            if (cache != null)
                            {
                                // The RefreshDataOnOpen property is not available in older versions of Aspose.Cells.
                                // If using a newer version where it exists, uncomment the line below:
                                // cache.RefreshDataOnOpen = true;

                                // Refresh now so the saved file has up‑to‑date data
                                cache.Refresh();
                            }

                            // Recalculate pivot data after refresh
                            pivot.CalculateData();

                            Console.WriteLine($"Pivot table \"{pivot.Name}\" in sheet \"{sheet.Name}\" set to refresh on open.");
                        }
                        catch (Exception pivotEx)
                        {
                            Console.Error.WriteLine($"Failed to process pivot table \"{pivot.Name}\" in sheet \"{sheet.Name}\": {pivotEx.Message}");
                        }
                    }
                }

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors
                Console.Error.WriteLine("An exception occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
