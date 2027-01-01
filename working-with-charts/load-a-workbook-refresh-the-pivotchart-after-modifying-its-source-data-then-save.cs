// Title: Refresh a PivotChart after modifying source cells and save the workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells refresh PivotChart after changing cell values | How to update pivot cache and refresh linked PivotChart with Aspose.Cells .NET | Programmatically modify source data then refresh all PivotTables before saving workbook in Aspose.Cells | Aspose.Cells .NET example to recalculate PivotTables and PivotCharts after data edit | Save workbook as XLSX after pivot refresh using Aspose.Cells C#
// Tags: pivotchart refresh after data change Aspose.Cells | refresh pivotcache with RefreshData Aspose.Cells .NET | recalculate pivot tables after source cell update Aspose.Cells | save workbook as xlsx after pivot refresh Aspose.Cells | iterate worksheets to refresh pivot tables C# Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotChartRefreshDemo
{
    // The sample loads 'input.xlsx' into an Aspose.Cells Workbook, updates cell values (B2 and C5), iterates through every worksheet to refresh each PivotTable by calling RefreshData and CalculateData (which also updates linked PivotCharts), and finally saves the modified workbook as 'output.xlsx' in XLSX format.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputFile = "input.xlsx";
            const string outputFile = "output.xlsx";

            // Verify that the input file exists before attempting to load it.
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file \"{inputFile}\" not found.");
                return;
            }

            try
            {
                // 1. Load the workbook.
                Workbook workbook = new Workbook(inputFile);
                Console.WriteLine("Workbook loaded successfully.");

                // 2. Modify source data that the PivotChart uses.
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                cells["B2"].PutValue(150);   // Example modification.
                cells["C5"].PutValue(250);
                Console.WriteLine("Source data modified.");

                // 3. Refresh every PivotTable in the workbook (PivotCharts are linked to PivotTables).
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    foreach (PivotTable pivotTable in ws.PivotTables)
                    {
                        try
                        {
                            Console.WriteLine($"Refreshing PivotTable \"{pivotTable.Name}\" on sheet \"{ws.Name}\".");

                            pivotTable.RefreshData();      // Refresh underlying pivot cache.
                            pivotTable.CalculateData();    // Recalculate pivot data.

                            Console.WriteLine($"PivotTable \"{pivotTable.Name}\" refreshed.");
                        }
                        catch (Exception exPivot)
                        {
                            Console.WriteLine($"Failed to refresh PivotTable \"{pivotTable.Name}\": {exPivot.Message}");
                        }
                    }
                }

                // 4. Save the updated workbook.
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved as \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
