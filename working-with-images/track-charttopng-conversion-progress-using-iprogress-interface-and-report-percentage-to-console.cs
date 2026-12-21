// Title: C# console app to convert an Excel chart to PNG with real‑time progress reporting using Aspose.Cells IProgress callback
// Common Searches: c# track Aspose.Cells chart export progress to console | how to use IPageSavingCallback for chart to PNG conversion in Aspose.Cells | report percentage during chart image rendering with Aspose.Cells and IProgress | monitor Aspose.Cells Chart.ToImage operation progress in .NET | display conversion progress while saving Excel chart as PNG using C#
// Tags: Aspose.Cells chart to PNG conversion with progress callback | IProgress<int> console reporting for Aspose.Cells rendering | IPageSavingCallback implementation for chart image export | ImageOrPrintOptions PNG export with progress monitoring | C# chart rendering progress using Aspose.Cells API

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace ChartToPngProgressDemo
{
    // Simple IProgress implementation that writes percentage to the console.
    // The example demonstrates how to export an Excel chart to a PNG file while reporting conversion progress to the console. It creates a simple IProgress<int> implementation, wires it to an IPageSavingCallback, configures ImageOrPrintOptions for PNG output, and calls Chart.ToImage. Progress percentages are written at the start and end of each page (chart) save operation, providing real‑time feedback during the rendering process.
    class ConsoleProgress : IProgress<int>
    {
        public void Report(int value)
        {
            // Clamp value between 0 and 100 for safety.
            int percent = Math.Max(0, Math.Min(100, value));
            Console.WriteLine($"Conversion progress: {percent}%");
        }
    }

    // Callback that forwards Aspose.Cells page‑saving events to the IProgress instance.
    class ChartSavingCallback : IPageSavingCallback
    {
        private readonly IProgress<int> _progress;

        public ChartSavingCallback(IProgress<int> progress)
        {
            _progress = progress ?? throw new ArgumentNullException(nameof(progress));
        }

        // Called when a page (in this case the chart) starts being saved.
        public void PageStartSaving(PageStartSavingArgs args)
        {
            int percent = (int)((args.PageIndex) * 100.0 / args.PageCount);
            _progress.Report(percent);
        }

        // Called when a page finishes being saved.
        public void PageEndSaving(PageEndSavingArgs args)
        {
            int percent = (int)((args.PageIndex + 1) * 100.0 / args.PageCount);
            _progress.Report(percent);
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            const string inputFile = "input.xlsx";
            const string outputFile = "chart.png";

            try
            {
                // Ensure the input file exists; otherwise create a new workbook.
                Workbook workbook;
                if (File.Exists(inputFile))
                {
                    workbook = new Workbook(inputFile);
                }
                else
                {
                    Console.WriteLine($"Input file '{inputFile}' not found. Creating a new workbook.");
                    workbook = new Workbook();
                }

                Worksheet sheet = workbook.Worksheets[0];

                // Ensure there is at least one chart. If not, create a simple chart.
                if (sheet.Charts.Count == 0)
                {
                    // Add sample data.
                    sheet.Cells["A1"].PutValue("Category");
                    sheet.Cells["B1"].PutValue("Value");
                    for (int i = 2; i <= 6; i++)
                    {
                        sheet.Cells[$"A{i}"].PutValue($"Item {i - 1}");
                        sheet.Cells[$"B{i}"].PutValue(i * 10);
                    }

                    // Create a column chart.
                    int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 20, 10);
                    Chart chart = sheet.Charts[chartIndex];
                    chart.NSeries.Add("B2:B6", true);
                    chart.NSeries.CategoryData = "A2:A6";
                    chart.Title.Text = "Sample Chart";
                }

                // Get the first chart.
                Chart chartToConvert = sheet.Charts[0];

                // Prepare image options for PNG output.
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Png
                };

                // Attach the progress callback.
                IProgress<int> progress = new ConsoleProgress();
                imgOptions.PageSavingCallback = new ChartSavingCallback(progress);

                // Perform the conversion.
                Console.WriteLine("Starting chart to PNG conversion...");
                chartToConvert.ToImage(outputFile, imgOptions);
                Console.WriteLine($"Chart successfully saved to '{outputFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during conversion: {ex.Message}");
            }
        }
    }
}
