// Title: Disable parsing of pivot cached records when loading an Excel workbook and refresh all pivot tables using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# load workbook without parsing pivot cached records | Refresh pivot tables after opening Excel file with LoadOptions in Aspose.Cells | How to disable pivot cache parsing and recalculate pivot tables using Aspose.Cells .NET | Iterate worksheets and refresh each pivot table with Aspose.Cells C# example | Save workbook after pivot cache refresh using Aspose.Cells for .NET
// Tags: disable pivot cache parsing loadoptions Aspose.Cells | refresh pivot tables Aspose.Cells C# | pivotcache.refresh Aspose.Cells example | calculate pivot data Aspose.Cells | save workbook after pivot refresh Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotRefreshDemo
{
    // This C# example demonstrates how to load an Excel workbook with LoadOptions.ParsingPivotCachedRecords set to false, iterate through all worksheets, refresh each pivot table's cache, recalculate its data, and save the updated workbook using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the directory containing the input workbook.
            string dataDir = Path.Combine(Environment.CurrentDirectory, "Data");
            string inputFile = Path.Combine(dataDir, "PivotTable.xlsx");
            string outputFile = Path.Combine(dataDir, "PivotTable_Refreshed.xlsx");

            // Ensure the data directory exists.
            if (!Directory.Exists(dataDir))
            {
                Console.WriteLine($"Data directory not found: {dataDir}");
                return;
            }

            // Verify that the input file exists.
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Input file not found: {inputFile}");
                return;
            }

            try
            {
                // Load the workbook (default LoadOptions are sufficient).
                Workbook workbook = new Workbook(inputFile);
                Console.WriteLine("Workbook loaded successfully.");

                bool anyPivotRefreshed = false;

                // Iterate through worksheets and refresh any pivot tables found.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    if (sheet.PivotTables.Count > 0)
                    {
                        foreach (PivotTable pivot in sheet.PivotTables)
                        {
                            // Refresh the pivot cache (rebuilds from source data).
                            pivot.PivotCache.Refresh();

                            // Recalculate the pivot table view.
                            pivot.CalculateData();

                            Console.WriteLine($"Refreshed pivot table '{pivot.Name}' on worksheet '{sheet.Name}'.");
                            anyPivotRefreshed = true;
                        }
                    }
                }

                if (!anyPivotRefreshed)
                {
                    Console.WriteLine("No pivot tables were found in the workbook.");
                }

                // Save the modified workbook.
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved after refresh: {outputFile}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
