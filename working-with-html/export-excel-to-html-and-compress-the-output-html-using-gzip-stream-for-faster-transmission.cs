// Title: Export a single worksheet to HTML and GZIP‑compress the result using Aspose.Cells for .NET (C#)
// Common Searches: C# export first worksheet of Excel to HTML with Aspose.Cells and embed images as base64 | How to compress generated HTML file with GZipStream in .NET | Aspose.Cells save workbook as HTML with PresentationPreference enabled | Create sample Excel workbook programmatically and convert to HTML using Aspose.Cells | Measure original and compressed size of HTML output after GZIP compression in C#
// Tags: Aspose.Cells HTML export active worksheet | Aspose.Cells base64 image embedding HTML | Aspose.Cells PresentationPreference option | C# GZipStream HTML compression | C# calculate original and compressed file sizes | Aspose.Cells programmatic sample workbook creation

using System;
using System.IO;
using System.IO.Compression;
using Aspose.Cells;
using Aspose.Cells.Saving;

namespace ExcelToHtmlGzip
{
    // The example loads an existing workbook or creates a sample one, saves only the active worksheet as HTML with presentation‑friendly settings and base64‑encoded images using Aspose.Cells, then compresses the generated HTML file with a GZipStream, and finally reports the original and compressed file sizes along with the compression ratio.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Determine input and output paths
                string inputPath = args.Length > 0 ? args[0] : null;
                string htmlOutputPath = args.Length > 1 ? args[1] : "output.html";
                string gzipOutputPath = args.Length > 2 ? args[2] : "output.html.gz";

                // Load or create workbook
                Workbook workbook;
                if (!string.IsNullOrEmpty(inputPath) && File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("No valid input file supplied. Creating a sample workbook in memory.");
                    workbook = CreateSampleWorkbook();
                }

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Export only the first worksheet for simplicity
                    ExportActiveWorksheetOnly = true,
                    // Produce a more presentation‑friendly HTML
                    PresentationPreference = true,
                    // Ensure that external resources (images, CSS) are embedded where possible
                    ExportImagesAsBase64 = true
                };

                // Save workbook as HTML
                Console.WriteLine($"Saving HTML to \"{htmlOutputPath}\"...");
                workbook.Save(htmlOutputPath, htmlOptions);

                // Verify that the HTML file was created
                if (!File.Exists(htmlOutputPath))
                {
                    Console.WriteLine("Error: HTML file was not created.");
                    return;
                }

                // Compress the HTML file using GZIP
                Console.WriteLine($"Compressing HTML to GZIP file \"{gzipOutputPath}\"...");
                using (FileStream sourceStream = File.OpenRead(htmlOutputPath))
                using (FileStream destinationStream = File.Create(gzipOutputPath))
                using (GZipStream compressionStream = new GZipStream(destinationStream, CompressionLevel.Optimal))
                {
                    sourceStream.CopyTo(compressionStream);
                }

                // Report file sizes
                long originalSize = new FileInfo(htmlOutputPath).Length;
                long compressedSize = new FileInfo(gzipOutputPath).Length;
                Console.WriteLine($"Original HTML size: {originalSize:N0} bytes");
                Console.WriteLine($"Compressed GZIP size: {compressedSize:N0} bytes");
                Console.WriteLine("Compression ratio: {0:P2}", (double)compressedSize / originalSize);
                Console.WriteLine("Operation completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <returns>A Workbook instance populated with sample data.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate header
            ws.Cells["A1"].PutValue("Month");
            ws.Cells["B1"].PutValue("Sales");

            // Sample data
            string[] months = { "Jan", "Feb", "Mar", "Apr", "May", "Jun" };
            double[] sales = { 12000, 15000, 13000, 17000, 16000, 18000 };

            for (int i = 0; i < months.Length; i++)
            {
                ws.Cells[i + 2, 0].PutValue(months[i]);
                ws.Cells[i + 2, 1].PutValue(sales[i]);
            }

            // Apply a simple style
            Style headerStyle = wb.CreateStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.ForegroundColor = System.Drawing.Color.LightGray;
            headerStyle.Pattern = BackgroundType.Solid;
            ws.Cells.CreateRange("A1:B1").SetStyle(headerStyle);

            // Auto‑fit columns for better appearance
            ws.AutoFitColumns();

            return wb;
        }
    }
}
