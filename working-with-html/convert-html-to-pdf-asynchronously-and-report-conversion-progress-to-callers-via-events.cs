// Title: Asynchronous HTML‑to‑PDF conversion with progress events using Aspose.Cells for .NET
// Common Searches: how to perform asynchronous HTML to PDF conversion with Aspose.Cells in C# | c# Aspose.Cells report PDF conversion progress via events | using IPageSavingCallback to get conversion percentage when saving PDF from HTML | async task run Aspose.Cells workbook save to PDF with progress callback | convert large HTML file to PDF without blocking UI using Aspose.Cells
// Tags: async html to pdf conversion Aspose.Cells | page saving callback for PDF progress | load html workbook Aspose.Cells | c# event based conversion progress reporting | pdfsaveoptions page saving callback

using System;
using System.IO;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace HtmlToPdfAsyncDemo
{
    // Event arguments for progress reporting
    // The example defines an HtmlToPdfConverter class that exposes a ProgressChanged event and provides an async ConvertAsync method. It validates file paths, loads the HTML file into an Aspose.Cells Workbook with LoadOptions (Html format), configures PdfSaveOptions with a custom IPageSavingCallback that calculates percentage based on the current page index, raises the progress event, and saves the workbook as a PDF. A console program shows how to subscribe to the event and run the conversion without blocking the caller.
    public class ConversionProgressEventArgs : EventArgs
    {
        public int Percentage { get; }

        public ConversionProgressEventArgs(int percentage)
        {
            Percentage = percentage;
        }
    }

    // Converter class that performs HTML‑>PDF conversion asynchronously
    public class HtmlToPdfConverter
    {
        // Event raised whenever a page is processed
        public event EventHandler<ConversionProgressEventArgs> ProgressChanged;

        // Internal method to raise the ProgressChanged event safely
        private void OnProgressChanged(int percentage)
        {
            ProgressChanged?.Invoke(this, new ConversionProgressEventArgs(percentage));
        }

        // Public async API
        public async Task ConvertAsync(string htmlFilePath, string pdfOutputPath)
        {
            if (string.IsNullOrWhiteSpace(htmlFilePath))
                throw new ArgumentException("HTML file path must be provided.", nameof(htmlFilePath));

            if (string.IsNullOrWhiteSpace(pdfOutputPath))
                throw new ArgumentException("PDF output path must be provided.", nameof(pdfOutputPath));

            if (!File.Exists(htmlFilePath))
                throw new FileNotFoundException("HTML input file not found.", htmlFilePath);

            // Run the conversion on a background thread to avoid blocking the caller
            await Task.Run(() =>
            {
                // Load the HTML file into a workbook
                var loadOptions = new LoadOptions(LoadFormat.Html);
                var workbook = new Workbook(htmlFilePath, loadOptions);

                // Configure PDF save options with a page‑saving callback
                var pdfSaveOptions = new PdfSaveOptions
                {
                    // You can customize PDF options here (e.g., compliance, one page per sheet, etc.)
                    OnePagePerSheet = false,
                    PageSavingCallback = new PageSavingCallback(this)
                };

                // Ensure the output directory exists
                var outputDir = Path.GetDirectoryName(pdfOutputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as PDF; the callback will report progress
                workbook.Save(pdfOutputPath, pdfSaveOptions);
            });
        }

        // Implementation of IPageSavingCallback that forwards progress to the converter
        private class PageSavingCallback : IPageSavingCallback
        {
            private readonly HtmlToPdfConverter _parent;

            public PageSavingCallback(HtmlToPdfConverter parent)
            {
                _parent = parent ?? throw new ArgumentNullException(nameof(parent));
            }

            // Called when a page starts saving – we can compute progress here
            public void PageStartSaving(PageStartSavingArgs args)
            {
                // args.PageCount is the total number of pages that will be generated
                // args.PageIndex is zero‑based index of the current page
                if (args.PageCount > 0)
                {
                    int percent = (int)Math.Round(((double)(args.PageIndex + 1) / args.PageCount) * 100);
                    _parent.OnProgressChanged(percent);
                }
            }

            // Called when a page finishes saving – not needed for progress but kept for completeness
            public void PageEndSaving(PageEndSavingArgs args)
            {
                // No additional action required; progress already reported in PageStartSaving
            }
        }
    }

    class Program
    {
        static async Task Main(string[] args)
        {
            // Example usage:
            //   dotnet run -- "input.html" "output.pdf"
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: HtmlToPdfAsyncDemo <inputHtmlPath> <outputPdfPath>");
                return;
            }

            string htmlPath = args[0];
            string pdfPath = args[1];

            var converter = new HtmlToPdfConverter();

            // Subscribe to progress events
            converter.ProgressChanged += (sender, e) =>
            {
                Console.WriteLine($"Conversion progress: {e.Percentage}%");
            };

            try
            {
                Console.WriteLine("Starting asynchronous HTML‑to‑PDF conversion...");
                await converter.ConvertAsync(htmlPath, pdfPath);
                Console.WriteLine($"Conversion completed successfully. PDF saved to: {pdfPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during conversion: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
