// Title: Add a column PivotChart to an existing XLS workbook and bind it to a PivotTable using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add column PivotChart to existing XLS workbook | How to bind a PivotChart to a PivotTable in an XLS file with Aspose.Cells | Refresh PivotTable cache and create PivotChart in Excel 97-2003 using Aspose.Cells | Save workbook with PivotChart as Excel97To2003 format using C# | Aspose.Cells create PivotChart from an existing PivotTable in .NET
// Tags: Aspose.Cells column PivotChart creation | PivotChart binding to PivotTable C# | PivotTable cache refresh Aspose.Cells | Excel97To2003 workbook save Aspose.Cells | Chart addition to worksheet Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Charts;

namespace AsposeCellsPivotChartDemo
{
    // The example loads an existing XLS workbook, checks for a PivotTable on the first worksheet, refreshes its cache, adds a column chart, binds the chart to the PivotTable via the PivotSource property, refreshes the chart data, and saves the updated workbook in Excel 97-2003 format.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputPath = "input.xls";
            string outputPath = "output.xls";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the existing workbook (XLS format)
                Workbook workbook = new Workbook(inputPath);

                // Assume the first worksheet contains the PivotTable we need
                Worksheet worksheet = workbook.Worksheets[0];

                // Ensure the worksheet has at least one PivotTable
                if (worksheet.PivotTables.Count == 0)
                {
                    Console.WriteLine("Error: No PivotTable found in the first worksheet.");
                    return;
                }

                // Get the first PivotTable
                PivotTable pivotTable = worksheet.PivotTables[0];

                // Refresh the PivotTable data using the recommended API
                pivotTable.PivotCache.Refresh();
                pivotTable.CalculateData();

                // Add a new chart (Column chart) to the worksheet
                // Parameters: ChartType, topRow, leftColumn, bottomRow, rightColumn
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 5);
                Chart chart = worksheet.Charts[chartIndex];

                // Bind the chart to the existing PivotTable
                // The PivotSource string format is: "SheetName!PivotTableName"
                chart.PivotSource = $"{worksheet.Name}!{pivotTable.Name}";

                // Refresh the chart so it picks up the PivotTable data
                chart.RefreshPivotData();

                // Save the workbook with the new PivotChart (Excel 97-2003 format)
                workbook.Save(outputPath, SaveFormat.Excel97To2003);

                Console.WriteLine($"Success: Workbook saved with PivotChart to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
