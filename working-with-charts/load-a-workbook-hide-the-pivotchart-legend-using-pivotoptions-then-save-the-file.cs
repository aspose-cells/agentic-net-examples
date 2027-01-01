// Title: Hide the legend of a PivotChart and disable all PivotOptions drop‑zone controls in an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# hide legend of a PivotChart in an existing workbook | how to disable pivot chart drop‑zone controls with Aspose.Cells .NET | remove legend from a PivotChart and hide PivotOptions drop zones programmatically | C# code to turn off all PivotOptions drop zones before saving an XLSX file | Aspose.Cells hide PivotChart legend and suppress pivot drop zones
// Tags: pivotchart legend hide Aspose.Cells | pivotoptions drop zones disable .NET | c# hide pivotchart legend | aspocells modify pivotchart drop zones | save workbook after pivotchart changes

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Pivot;

namespace HidePivotChartLegend
{
    // The example loads an existing XLSX workbook, finds the first PivotChart, hides its legend by setting Legend.IsDeleted, configures the chart's PivotOptions to turn off all drop‑zone displays, and then saves the updated workbook to a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output workbooks
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file '{inputPath}' does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Assume the first worksheet contains the PivotChart
                Worksheet sheet = workbook.Worksheets[0];

                // Locate the first chart linked to a PivotTable
                Chart pivotChart = null;
                foreach (Chart chart in sheet.Charts)
                {
                    if (!string.IsNullOrEmpty(chart.PivotSource))
                    {
                        pivotChart = chart;
                        break;
                    }
                }

                if (pivotChart == null)
                {
                    Console.WriteLine("No PivotChart found in the first worksheet.");
                    return;
                }

                // Hide the legend of the PivotChart
                // The Legend object does not have an IsVisible property; use IsDeleted to hide it
                if (pivotChart.Legend != null)
                {
                    pivotChart.Legend.IsDeleted = true;
                    Console.WriteLine("PivotChart legend has been hidden.");
                }
                else
                {
                    Console.WriteLine("PivotChart does not contain a legend object.");
                }

                // Configure PivotOptions to hide all drop‑zone controls (optional)
                PivotOptions options = pivotChart.PivotOptions;
                options.DropZonesVisible = false;
                options.DropZoneCategories = false;
                options.DropZoneData = false;
                options.DropZoneFilter = false;
                options.DropZoneSeries = false;
                Console.WriteLine("PivotOptions configured to hide all drop‑zone controls.");

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
