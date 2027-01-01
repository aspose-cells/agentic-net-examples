// Title: Create a PivotChart with multiple value fields and assign custom colors to each series in an existing XLS workbook using Aspose.Cells for .NET
// Common Searches: aspnet create pivot chart from existing xls file with two data fields using Aspose.Cells | set series color in pivot chart programmatically with Aspose.Cells C# | add pivot table and pivot chart to an XLS workbook and customize series colors in C# | save pivot chart as Excel 97-2003 file using Aspose.Cells .NET API
// Tags: pivot chart creation Aspose.Cells | custom series colors Aspose.Cells | multiple data fields pivot chart | xls save options Aspose.Cells | refresh pivot table data Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Charts;

namespace PivotChartExample
{
    // The example loads an existing XLS workbook, creates a PivotTable if missing, adds a column PivotChart linked to that table, assigns distinct colors to the first two data series, refreshes the chart data, and saves the workbook back to Excel 97‑2003 format using XlsSaveOptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            string inputPath = "input.xls";
            string outputPath = "output.xls";

            try
            {
                // Verify that the input file exists
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found: {inputPath}");
                    return;
                }

                // Load the existing XLS workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet sheet = workbook.Worksheets[0]; // assume data is on the first sheet

                // ------------------------------------------------------------
                // 1. Ensure there is a PivotTable. If none exists, create one.
                // ------------------------------------------------------------
                PivotTable pivotTable = null;
                if (sheet.PivotTables.Count > 0)
                {
                    pivotTable = sheet.PivotTables[0];
                }
                else
                {
                    // Define the source data range – adjust to match your file
                    // Here we assume data occupies A1:C10 (Header row + 9 data rows)
                    string sourceRange = "A1:C10";
                    // Destination cell for the pivot table
                    string destCell = "E3";

                    // Add a new pivot table (using the overload available in the current API)
                    int pivotIndex = sheet.PivotTables.Add(sourceRange, destCell, "PivotTable1");
                    pivotTable = sheet.PivotTables[pivotIndex];

                    // Add fields – adjust field names to match your source data
                    pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
                    pivotTable.AddFieldToArea(PivotFieldType.Data, "Amount");
                    pivotTable.AddFieldToArea(PivotFieldType.Data, "Quantity");
                }

                // Refresh and calculate the pivot data
                pivotTable.RefreshData();   // non‑obsolete refresh
                pivotTable.CalculateData();

                // ------------------------------------------------------------
                // 2. Create a PivotChart that uses the PivotTable as its source
                // ------------------------------------------------------------
                // Add a chart (Column type) somewhere on the sheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 15, 0, 30, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Link the chart to the pivot table
                chart.PivotSource = $"{sheet.Name}!{pivotTable.Name}";

                // Refresh the chart so that series are generated from the pivot data
                chart.RefreshPivotData();

                // ------------------------------------------------------------
                // 3. Assign individual colors to each value field (series)
                // ------------------------------------------------------------
                if (chart.NSeries.Count >= 2)
                {
                    chart.NSeries[0].Area.ForegroundColor = Color.Red;   // First value field series
                    chart.NSeries[1].Area.ForegroundColor = Color.Blue;  // Second value field series
                }
                else
                {
                    Console.WriteLine($"Warning: Expected at least two series in the chart, but found {chart.NSeries.Count}");
                }

                // ------------------------------------------------------------
                // 4. Save the workbook as XLS (Excel 97-2003) using XlsSaveOptions
                // ------------------------------------------------------------
                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                XlsSaveOptions saveOptions = new XlsSaveOptions();
                workbook.Save(outputPath, saveOptions);

                Console.WriteLine($"PivotChart created and saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
