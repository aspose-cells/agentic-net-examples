// Title: Refresh an Excel pivot table after loading with LoadOptions.ParsingPivotCachedRecords enabled using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# load workbook with ParsingPivotCachedRecords and refresh pivot table | How to enable pivot cache parsing and recalculate pivot tables in Aspose.Cells .NET | Refresh pivot table data after loading XLSX with LoadOptions in Aspose.Cells | C# code to refresh and calculate pivot tables using Aspose.Cells after loading workbook | ParsingPivotCachedRecords true example for pivot table refresh in Aspose.Cells
// Tags: ParsingPivotCachedRecords option Aspose.Cells | refresh pivot table data C# | calculate pivot table Aspose.Cells | load XLSX with pivot cache enabled | pivot cache parsing Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotRefresh
{
    // The example creates LoadOptions with ParsingPivotCachedRecords set to true, loads an XLSX workbook, locates the first pivot table, refreshes its data, recalculates the pivot, and saves the updated workbook to a new file.
    class Program
    {
        static void Main()
        {
            // Paths to the input and output Excel files.
            string dataDir = Path.Combine(Directory.GetCurrentDirectory(), "Data");
            string inputFile = Path.Combine(dataDir, "PivotData.xlsx");
            string outputFile = Path.Combine(dataDir, "PivotData_Refreshed.xlsx");

            // Ensure the data directory exists.
            if (!Directory.Exists(dataDir))
            {
                Console.WriteLine($"Data directory does not exist: {dataDir}");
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
                // 1. Create LoadOptions and enable parsing of pivot cached records.
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
                {
                    ParsingPivotCachedRecords = true
                };

                // 2. Load the workbook using the configured LoadOptions.
                Workbook workbook = new Workbook(inputFile, loadOptions);

                // 3. Locate the first pivot table in the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];
                if (worksheet.PivotTables.Count == 0)
                {
                    Console.WriteLine("No pivot tables were found in the first worksheet.");
                    return;
                }

                PivotTable pivotTable = worksheet.PivotTables[0];

                // 4. Refresh the pivot cache and recalculate the pivot table.
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // Ensure the output directory exists before saving.
                string outputDir = Path.GetDirectoryName(outputFile);
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // 5. Save the workbook with the refreshed pivot table.
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to: {outputFile}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
