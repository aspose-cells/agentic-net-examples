// Title: Refresh all pivot tables in an XLSX workbook with Aspose.Cells for .NET (C#)
// Common Searches: C# code to refresh pivot tables in an existing Excel file using Aspose.Cells | How to programmatically update the pivot cache and recalculate data with Aspose.Cells .NET | Refresh every pivot table and save the workbook to a new file in a C# console application | Aspose.Cells example for detecting and handling workbooks that contain no pivot tables | Refresh pivot tables in an XLSX workbook and preserve formatting with Aspose.Cells for .NET
// Tags: refresh pivot tables Aspose.Cells | pivot cache refresh .NET | calculate pivot data Aspose.Cells | iterate worksheets pivot tables C# | save workbook after pivot refresh Aspose.Cells | detect missing pivot tables Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotRefreshDemo
{
    // The sample loads an XLSX workbook, walks through each worksheet to find pivot tables, refreshes each pivot's data cache, recalculates the pivot, and saves the updated workbook. It also reports when no pivot tables are present.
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
                Console.WriteLine($"Error: Input file not found at '{inputPath}'.");
                return;
            }

            try
            {
                // Load the workbook containing the pivot table(s)
                Workbook workbook = new Workbook(inputPath);
                bool pivotFound = false;

                // Iterate through all worksheets and their pivot tables
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    foreach (PivotTable pivot in sheet.PivotTables)
                    {
                        pivotFound = true;
                        Console.WriteLine($"Refreshing pivot table '{pivot.Name}' in worksheet '{sheet.Name}'.");

                        // Refresh the pivot cache from the source data
                        pivot.RefreshData();

                        // Recalculate the pivot table based on the refreshed cache
                        pivot.CalculateData();
                    }
                }

                if (!pivotFound)
                {
                    Console.WriteLine("No pivot tables were found in the workbook.");
                }
                else
                {
                    // Save the updated workbook
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
