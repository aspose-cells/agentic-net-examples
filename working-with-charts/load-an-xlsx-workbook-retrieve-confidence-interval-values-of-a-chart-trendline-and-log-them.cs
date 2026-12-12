// Title: Load an XLSX workbook with Aspose.Cells for .NET, enumerate chart trendlines, and log that confidence interval values are not exposed
// Common Searches: Aspose.Cells C# how to read chart trendlines from an Excel file | retrieve trendline properties from XLSX workbook using Aspose.Cells .NET | log chart trendline names and details in a C# console application | Aspose.Cells API missing confidence interval for chart trendlines | enumerate worksheets and charts to extract trendline data with Aspose.Cells
// Tags: Aspose.Cells read chart trendlines .NET | enumerate worksheets and charts Aspose.Cells | console logging of trendline properties C# | confidence interval data unavailable Aspose.Cells | process XLSX workbook with Aspose.Cells API

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace TrendlineConfidenceLogger
{
    // The example loads a specified XLSX workbook using Aspose.Cells for .NET, iterates through each worksheet, chart, series, and attached trendlines, writes each trendline's name to the console, and notes that confidence interval values are not directly accessible through the Aspose.Cells API.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the input file path.
            string inputPath = (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
                ? args[0]
                : "input.xlsx";

            // Verify that the file exists before attempting to load it.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook \"{inputPath}\" loaded successfully.");

                // Iterate through all worksheets.
                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    // Iterate through all charts on the worksheet.
                    foreach (Chart chart in worksheet.Charts)
                    {
                        Console.WriteLine($"Processing Chart (Type: {chart.Type}) on Worksheet \"{worksheet.Name}\".");

                        // Iterate through all series in the chart.
                        foreach (Series series in chart.NSeries)
                        {
                            // Iterate through all trendlines attached to the series.
                            foreach (Trendline trendline in series.TrendLines)
                            {
                                Console.WriteLine($"  Trendline Name: {trendline.Name}");

                                // Aspose.Cells does not expose confidence level/interval properties directly.
                                // If needed, these values can be calculated manually based on the trendline type.
                                // Here we simply indicate that the data is not available via the API.
                                Console.WriteLine("    Confidence data is not directly accessible via Aspose.Cells API.");
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred while processing the workbook: {ex.Message}");
            }
        }
    }
}
