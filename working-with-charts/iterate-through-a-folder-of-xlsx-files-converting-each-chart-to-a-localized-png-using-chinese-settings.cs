// Title: Batch convert Excel chart objects to Chinese‑localized 300 dpi PNG images using Aspose.Cells for .NET
// Common Searches: C# code to export all charts from multiple .xlsx workbooks as PNG with zh‑CN culture | How to render Excel charts to high‑resolution PNG files in a folder using Aspose.Cells | Batch processing Excel charts to localized images in .NET Core | Set Chinese globalization for chart image export with Aspose.Cells | Save each chart in a workbook to separate PNG files programmatically
// Tags: Aspose.Cells chart to PNG batch conversion | Chinese locale settings Aspose.Cells | C# render Excel chart as high‑resolution image | Iterate worksheets charts Aspose.Cells | Export chart images from multiple workbooks .NET

using System;
using System.Globalization;
using System.IO;
using System.Threading;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace ChartToLocalizedPng
{
    // The sample sets the thread culture to zh‑CN, scans a given directory for .xlsx files, loads each workbook with Aspose.Cells, iterates through all worksheets and their charts, and saves each chart as a 300 dpi PNG file named with the source workbook, sheet index, and chart index into a designated output folder.
    class Program
    {
        static void Main(string[] args)
        {
            // Resolve input and output directories
            string inputFolder = args.Length > 0 ? args[0] : Directory.GetCurrentDirectory();
            string outputFolder = args.Length > 1 ? args[1] : Path.Combine(Directory.GetCurrentDirectory(), "ChartImages");

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Input folder does not exist: {inputFolder}");
                return;
            }

            // Ensure output folder exists
            Directory.CreateDirectory(outputFolder);

            // Set Chinese (Simplified) culture – influences number/date formatting and Aspose.Cells globalization
            CultureInfo chineseCulture = new CultureInfo("zh-CN");
            Thread.CurrentThread.CurrentCulture = chineseCulture;
            Thread.CurrentThread.CurrentUICulture = chineseCulture;

            // Get all .xlsx files in the input folder
            string[] xlsxFiles = Directory.GetFiles(inputFolder, "*.xlsx", SearchOption.TopDirectoryOnly);
            if (xlsxFiles.Length == 0)
            {
                Console.WriteLine($"No .xlsx files found in {inputFolder}");
                return;
            }

            foreach (string filePath in xlsxFiles)
            {
                // Verify the file actually exists before attempting to load
                if (!File.Exists(filePath))
                {
                    Console.WriteLine($"File not found: {filePath}");
                    continue;
                }

                try
                {
                    Console.WriteLine($"Processing workbook: {Path.GetFileName(filePath)}");
                    Workbook workbook = new Workbook(filePath);

                    // Apply default globalization settings (they respect the current culture)
                    workbook.Settings.GlobalizationSettings = new GlobalizationSettings();

                    // Iterate through worksheets
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        // Iterate through charts on the worksheet
                        foreach (Chart chart in sheet.Charts)
                        {
                            try
                            {
                                // Determine a unique index for the chart within the sheet
                                int chartIndex = sheet.Charts.IndexOf(chart);

                                // Build a unique file name for each chart image
                                string baseName = Path.GetFileNameWithoutExtension(filePath);
                                string chartFileName = $"{baseName}_Sheet{sheet.Index}_Chart{chartIndex}.png";
                                string chartFilePath = Path.Combine(outputFolder, chartFileName);

                                // Configure image options – PNG with high resolution
                                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                                {
                                    ImageType = ImageType.Png,
                                    HorizontalResolution = 300,
                                    VerticalResolution = 300
                                };

                                // Render the chart to a PNG file
                                chart.ToImage(chartFilePath, imgOptions);
                                Console.WriteLine($"  Saved chart to: {chartFileName}");
                            }
                            catch (Exception chartEx)
                            {
                                Console.WriteLine($"  Error rendering chart on sheet {sheet.Name}: {chartEx.Message}");
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing file '{filePath}': {ex.Message}");
                }
            }

            Console.WriteLine("All done.");
        }
    }
}
