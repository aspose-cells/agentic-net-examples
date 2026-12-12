// Title: Convert PivotChart values to percentages in an existing XLS workbook using Aspose.Cells for .NET (C#)
// Common Searches: how to format pivot chart data labels as percentages with Aspose.Cells C# | enable drop zones and show values on a pivot chart in an XLS file using Aspose.Cells | refresh chart cache when saving an XLS workbook after modifying pivot charts in C# | iterate worksheets and update pivot chart series number format to 0% using Aspose.Cells | Aspose.Cells C# set PivotOptions DropZonesVisible true for pivot charts
// Tags: pivot chart data label percentage formatting Aspose.Cells | PivotOptions DropZonesVisible property C# | chart series number format 0% Aspose.Cells | refresh chart cache on XLS save Aspose.Cells | iterate worksheets and charts Aspose.Cells C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Pivot;

namespace PivotChartPercentageDemo
{
    // The example loads an existing XLS workbook, loops through each worksheet and its charts, detects PivotCharts via the PivotSource property, enables drop zones, configures each series to display data labels formatted as percentages ("0%"), and saves the workbook back to XLS while refreshing the chart cache.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed).
            string inputFile = "input.xls";
            string outputFile = "output.xls";

            // Verify that the input file exists.
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file \"{inputFile}\" does not exist.");
                return;
            }

            try
            {
                // Load the existing workbook.
                Workbook workbook = new Workbook(inputFile);

                // Process each worksheet.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Process each chart on the worksheet.
                    foreach (Chart chart in sheet.Charts)
                    {
                        // Identify a PivotChart by checking the PivotSource property.
                        if (!string.IsNullOrEmpty(chart.PivotSource))
                        {
                            Console.WriteLine($"Processing PivotChart \"{chart.Name}\" on sheet \"{sheet.Name}\".");

                            // Enable pivot controls (drop zones) on the chart.
                            PivotOptions pivotOptions = chart.PivotOptions;
                            pivotOptions.DropZonesVisible = true;

                            // Show data labels and format them as percentages.
                            foreach (Series series in chart.NSeries)
                            {
                                series.DataLabels.ShowValue = true;          // Show the value label.
                                series.DataLabels.NumberFormat = "0%";       // Display as percentage.
                            }
                        }
                    }
                }

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputFile);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook in XLS format with refreshed chart cache.
                XlsSaveOptions saveOptions = new XlsSaveOptions
                {
                    RefreshChartCache = true
                };

                workbook.Save(outputFile, saveOptions);
                Console.WriteLine($"Workbook saved successfully to \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
