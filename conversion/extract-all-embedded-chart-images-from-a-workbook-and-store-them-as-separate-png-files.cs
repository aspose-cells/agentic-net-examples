// Title: Extract all chart images from an Excel workbook and save them as PNG files with Aspose.Cells for .NET
// Common Searches: C# code to export each chart in an Excel file to separate PNG images using Aspose.Cells | How to batch extract chart images from a workbook with Aspose.Cells .NET API | Save Excel worksheet charts as high‑resolution PNG files programmatically | Aspose.Cells chart ToImage example for multiple sheets | Extract embedded chart graphics from .xlsx using C# and Aspose.Cells
// Tags: Aspose.Cells chart ToImage PNG export | C# extract Excel chart images | Workbook iterate worksheets charts Aspose.Cells | ImageOrPrintOptions high‑resolution chart export | Batch chart image extraction .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing; // Required for ImageType enum

namespace ExtractChartImages
{
    // The sample validates input, loads the workbook with Aspose.Cells, creates an output folder, iterates through every worksheet and its charts, and saves each chart as a PNG file using ImageOrPrintOptions set to 300 dpi. Files are named with sheet and chart indices, and the program logs successes, errors, and the total count of extracted chart images.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: ExtractChartImages <workbookPath> [outputDirectory]");
                return;
            }

            string workbookPath = args[0];
            string outputDir = args.Length > 1 ? args[1] : "ChartImages";

            // Verify workbook file exists
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: The workbook file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Ensure the output directory exists
                Directory.CreateDirectory(outputDir);

                // Load the workbook
                using (Workbook workbook = new Workbook(workbookPath))
                {
                    int totalCharts = 0;

                    // Iterate through each worksheet
                    for (int sheetIndex = 0; sheetIndex < workbook.Worksheets.Count; sheetIndex++)
                    {
                        Worksheet sheet = workbook.Worksheets[sheetIndex];
                        int chartCount = sheet.Charts.Count;

                        // Iterate through each chart in the worksheet
                        for (int chartIndex = 0; chartIndex < chartCount; chartIndex++)
                        {
                            Chart chart = sheet.Charts[chartIndex];

                            // Build a unique file name for each chart image
                            string chartFileName = Path.Combine(
                                outputDir,
                                $"Sheet{sheetIndex + 1}_Chart{chartIndex + 1}.png");

                            try
                            {
                                // Define image options (PNG format)
                                ImageOrPrintOptions options = new ImageOrPrintOptions
                                {
                                    ImageType = ImageType.Png,
                                    HorizontalResolution = 300,
                                    VerticalResolution = 300
                                };

                                // Save the chart as an image file
                                chart.ToImage(chartFileName, options);
                                Console.WriteLine($"Saved chart image: {chartFileName}");
                                totalCharts++;
                            }
                            catch (Exception chartEx)
                            {
                                Console.WriteLine($"Failed to save chart at Sheet{sheetIndex + 1}, Chart{chartIndex + 1}: {chartEx.Message}");
                            }
                        }
                    }

                    Console.WriteLine($"Extraction complete. {totalCharts} chart image(s) saved to \"{Path.GetFullPath(outputDir)}\".");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while extracting chart images:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
