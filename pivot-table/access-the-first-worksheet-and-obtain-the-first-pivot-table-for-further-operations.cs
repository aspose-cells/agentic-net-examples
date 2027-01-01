// Title: Retrieve and refresh the first pivot table on the first worksheet using Aspose.Cells for .NET (C#)
// Common Searches: C# code to access the first pivot table in a worksheet with Aspose.Cells | how to clear pivot filters and refresh data of a pivot table using Aspose.Cells .NET | Aspose.Cells example for loading a workbook and modifying its first pivot table | getting pivot table collection from the first sheet in Aspose.Cells C# | save workbook after updating a pivot table with Aspose.Cells
// Tags: retrieve first pivot table Aspose.Cells C# | pivot table collection access Aspose.Cells .NET | clear pivot filters Aspose.Cells | refresh and calculate pivot data Aspose.Cells | save workbook after pivot modification Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotDemo
{
    // The sample loads an Excel workbook, accesses the first worksheet, obtains the first pivot table from the worksheet's PivotTables collection, clears any existing filters, refreshes and recalculates the pivot data, and then saves the modified workbook to a specified output file.
    class Program
    {
        static void Main(string[] args)
        {
            Console.WriteLine("Aspose.Cells Pivot Table Access Demo");

            if (args.Length < 1)
            {
                Console.WriteLine("Usage: AsposeCellsPivotDemo.exe <inputWorkbookPath> [outputWorkbookPath]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length >= 2 ? args[1] : "PivotTableModified.xlsx";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook \"{inputPath}\" successfully.");

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];
                Console.WriteLine($"Accessed first worksheet: \"{worksheet.Name}\".");

                // Obtain the pivot tables collection
                PivotTableCollection pivotTables = worksheet.PivotTables;
                Console.WriteLine($"Pivot tables count in worksheet: {pivotTables.Count}.");

                if (pivotTables.Count == 0)
                {
                    Console.WriteLine("No pivot tables found in the first worksheet.");
                    return;
                }

                // Get the first pivot table
                PivotTable pivotTable = pivotTables[0];
                Console.WriteLine($"First pivot table name: \"{pivotTable.Name}\".");

                // Example operation: clear existing filters, refresh data, and recalculate
                Console.WriteLine("Clearing existing pivot filters...");
                pivotTable.PivotFilters.Clear();

                Console.WriteLine("Refreshing pivot data...");
                pivotTable.RefreshData();

                Console.WriteLine("Calculating pivot data...");
                pivotTable.CalculateData();

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Modified workbook saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
