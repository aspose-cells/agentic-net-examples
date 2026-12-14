// Title: Log the elapsed time of a pivot cache refresh with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells measure time taken to refresh pivot cache | how to log pivot table refresh duration using Aspose.Cells .NET | benchmark pivot cache refresh performance in a .xlsx workbook | using Stopwatch to time pivot table refresh with Aspose.Cells | record pivot cache refresh milliseconds in C# application
// Tags: pivot cache refresh timing Aspose.Cells | stopwatch measurement of pivot refresh C# | Aspose.Cells pivot table performance logging | measure pivot cache refresh duration .NET | log pivot refresh elapsed milliseconds Excel

using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotRefreshTiming
{
    // The sample loads an XLSX workbook, locates the first worksheet's pivot table, starts a Stopwatch, refreshes the pivot cache with PivotCache.Refresh(), stops the timer, outputs the elapsed milliseconds, optionally recalculates formulas, and saves the refreshed workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the Excel file that contains a pivot table.
            string inputFile = "PivotSample.xlsx";

            // Verify that the input file exists to avoid FileNotFoundException.
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: File not found -> {inputFile}");
                return;
            }

            try
            {
                // Load the workbook. No special option is required for parsing pivot cache records
                // in the standard Aspose.Cells API.
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
                Workbook workbook = new Workbook(inputFile, loadOptions);
                Console.WriteLine("Workbook loaded successfully.");

                // Locate the first pivot table in the first worksheet.
                Worksheet sheet = workbook.Worksheets[0];
                if (sheet.PivotTables.Count == 0)
                {
                    Console.WriteLine("No pivot tables found in the first worksheet.");
                    return;
                }

                PivotTable pivotTable = sheet.PivotTables[0];
                PivotCache pivotCache = pivotTable.PivotCache;

                // Refresh the pivot cache and measure the elapsed time.
                Stopwatch sw = Stopwatch.StartNew();
                pivotCache.Refresh(); // Refreshes data from the data source.
                sw.Stop();

                Console.WriteLine($"Pivot cache refresh completed in {sw.Elapsed.TotalMilliseconds} ms.");

                // Recalculate formulas after the refresh (optional).
                workbook.CalculateFormula();

                // Save the refreshed workbook.
                string outputFile = "PivotSample_Refreshed.xlsx";
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Refreshed workbook saved as: {outputFile}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
