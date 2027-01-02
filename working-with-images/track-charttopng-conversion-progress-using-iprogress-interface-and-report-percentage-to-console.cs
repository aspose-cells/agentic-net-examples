using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace ChartToPngProgressDemo
{
    // Implements Aspose.Cells IPageSavingCallback to report progress via IProgress<double>
    class PageSavingProgressCallback : IPageSavingCallback
    {
        private readonly IProgress<double> _progressReporter;

        public PageSavingProgressCallback(IProgress<double> progressReporter)
        {
            _progressReporter = progressReporter ?? throw new ArgumentNullException(nameof(progressReporter));
        }

        // Called before a page (or chart) starts saving
        public void PageStartSaving(PageStartSavingArgs args)
        {
            // Calculate percentage based on current page index (0‑based) and total page count
            double percent = ((args.PageIndex + 1) * 100.0) / args.PageCount;
            _progressReporter.Report(percent);
        }

        // Called after a page (or chart) has been saved – we do not need extra reporting here
        public void PageEndSaving(PageEndSavingArgs args)
        {
            // No additional action required; the start event already reported the progress.
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source Excel file that contains a chart
            const string sourceFile = "ChartSource.xlsx";
            // Output PNG file path
            const string outputPng = "ChartOutput.png";

            // Validate source file existence
            if (!File.Exists(sourceFile))
            {
                Console.WriteLine($"Error: Source file \"{sourceFile}\" not found.");
                return;
            }

            try
            {
                // Load workbook
                Workbook workbook = new Workbook(sourceFile);
                // Assume the first worksheet contains the chart we want to export
                Worksheet sheet = workbook.Worksheets[0];

                // Find the first chart in the worksheet
                Chart chart = null;
                foreach (Chart c in sheet.Charts)
                {
                    chart = c;
                    break;
                }

                if (chart == null)
                {
                    Console.WriteLine("No chart found in the first worksheet.");
                    return;
                }

                // Configure image options for PNG output
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Png,
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                // Set up progress reporting
                IProgress<double> progress = new Progress<double>(p =>
                    Console.WriteLine($"Chart conversion progress: {p:F2}%"));

                // Attach the custom page‑saving callback to the options
                imgOptions.PageSavingCallback = new PageSavingProgressCallback(progress);

                // Render the chart to a PNG file (output path first, then options)
                chart.ToImage(outputPng, imgOptions);

                Console.WriteLine($"Chart successfully saved to \"{outputPng}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred during conversion: {ex.Message}");
            }
        }
    }
}