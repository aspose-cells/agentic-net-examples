// Title: How to batch disable text wrapping for chart data labels in all worksheets using Aspose.Cells for .NET
// Common Searches: C# code to turn off text wrap on chart data labels for every sheet in an Excel file with Aspose.Cells | Iterate through all worksheets and charts to set DataLabels.IsTextWrapped = false in Aspose.Cells | Batch update Excel charts to remove data label wrapping using Aspose.Cells .NET API | Disable chart data label text wrapping across multiple worksheets programmatically | Aspose.Cells example for disabling text wrap on chart series data labels
// Tags: Aspose.Cells chart data label wrap setting | C# batch processing of Excel chart series | DataLabels.IsTextWrapped usage Aspose.Cells | modify chart series labels across worksheets | automate Excel chart label formatting .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace BatchChartDataLabelWrap
{
    // The example loads an Excel workbook, iterates through every worksheet and each chart within, accesses each series' DataLabels, sets IsTextWrapped to false to turn off text wrapping, and saves the updated file.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths.
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

            // Validate input file existence.
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook \"{inputPath}\" successfully.");

                // Iterate through all worksheets.
                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    Console.WriteLine($"Processing worksheet \"{worksheet.Name}\"...");

                    // Iterate through all charts in the current worksheet.
                    foreach (Chart chart in worksheet.Charts)
                    {
                        Console.WriteLine($"  Found chart of type {chart.Type}.");

                        // Iterate through all series of the chart.
                        foreach (Series series in chart.NSeries)
                        {
                            // Access the DataLabels object for the series.
                            DataLabels dataLabels = series.DataLabels;

                            // Disable text wrapping.
                            dataLabels.IsTextWrapped = false;

                            // Optional: ensure data labels are visible (not required by the task).
                            // dataLabels.ShowValue = true;

                            Console.WriteLine($"    Series \"{series.Name}\" data labels text wrap disabled.");
                        }
                    }
                }

                // Save the modified workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
