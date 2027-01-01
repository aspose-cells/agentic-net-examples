using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfCompressionDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files
            string inputPath = "input.xlsx";
            string outputPath = "output.pdf";

            try
            {
                Workbook workbook;

                // Load existing workbook if it exists; otherwise create a sample workbook
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook...");
                    workbook = CreateSampleWorkbook();
                }

                // ------------------------------------------------------------
                // Configure PDF save options with custom compression settings
                // ------------------------------------------------------------
                PdfSaveOptions pdfSaveOptions = new PdfSaveOptions();

                // Resample images to 150 DPI and set JPEG quality to 80%
                pdfSaveOptions.SetImageResample(150, 80);
                Console.WriteLine("Image resampling set to 150 DPI with 80% JPEG quality.");

                // NOTE: In some versions of Aspose.Cells the Compression property is not available.
                // If supported, you could enable Flate compression as shown below:
                // pdfSaveOptions.Compression = PdfCompressionType.Flate;

                // Save the workbook as PDF using the configured options
                Console.WriteLine($"Saving PDF to \"{outputPath}\"...");
                workbook.Save(outputPath, pdfSaveOptions);
                Console.WriteLine("PDF saved successfully.");

                // Report file size reduction compared to default PDF save options
                ReportSizeReduction(workbook, outputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during PDF conversion:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a sample workbook with some data and an embedded image.
        /// This helps demonstrate the effect of image resampling and compression.
        /// </summary>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate some text data
            ws.Cells["A1"].PutValue("Product");
            ws.Cells["B1"].PutValue("Price");
            ws.Cells["A2"].PutValue("Apple");
            ws.Cells["B2"].PutValue(1.20);
            ws.Cells["A3"].PutValue("Orange");
            ws.Cells["B3"].PutValue(0.80);
            ws.Cells["A4"].PutValue("Total");
            ws.Cells["B4"].Formula = "SUM(B2:B3)";

            // Insert an image (if a sample image file exists)
            string sampleImagePath = "sample.jpg";
            if (File.Exists(sampleImagePath))
            {
                try
                {
                    Console.WriteLine($"Embedding image \"{sampleImagePath}\" into the workbook...");
                    int pictureIndex = ws.Pictures.Add(5, 0, sampleImagePath);
                    ws.Pictures[pictureIndex].Placement = PlacementType.FreeFloating;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to embed image: {ex.Message}");
                }
            }
            else
            {
                Console.WriteLine($"Sample image \"{sampleImagePath}\" not found. Skipping image insertion.");
            }

            // Calculate formulas so that the total is evaluated
            wb.CalculateFormula();

            // Save the sample workbook for reference (optional)
            string tempWorkbookPath = "sample_created.xlsx";
            try
            {
                wb.Save(tempWorkbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Sample workbook saved as \"{tempWorkbookPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save sample workbook: {ex.Message}");
            }

            return wb;
        }

        /// <summary>
        /// Generates a simple size comparison between a PDF saved with default options
        /// and the PDF saved with custom compression settings.
        /// </summary>
        private static void ReportSizeReduction(Workbook originalWorkbook, string compressedPdfPath)
        {
            string defaultPdfPath = "default_output.pdf";

            try
            {
                // Save a temporary PDF with default options for comparison
                originalWorkbook.Save(defaultPdfPath, SaveFormat.Pdf);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create default PDF for size comparison: {ex.Message}");
                return;
            }

            long defaultSize = new FileInfo(defaultPdfPath).Length;
            long compressedSize = new FileInfo(compressedPdfPath).Length;

            Console.WriteLine();
            Console.WriteLine("=== Size Comparison ===");
            Console.WriteLine($"Default PDF size   : {FormatBytes(defaultSize)}");
            Console.WriteLine($"Compressed PDF size: {FormatBytes(compressedSize)}");

            if (defaultSize > 0)
            {
                double reductionPercent = 100.0 * (defaultSize - compressedSize) / defaultSize;
                Console.WriteLine($"Size reduction: {reductionPercent:F2}%");
            }

            // Clean up the temporary default PDF file
            try
            {
                File.Delete(defaultPdfPath);
            }
            catch
            {
                // Ignore any deletion errors
            }
        }

        /// <summary>
        /// Formats a byte count into a human‑readable string.
        /// </summary>
        private static string FormatBytes(long bytes)
        {
            const long KB = 1024;
            const long MB = KB * 1024;
            const long GB = MB * 1024;

            if (bytes >= GB) return $"{bytes / (double)GB:F2} GB";
            if (bytes >= MB) return $"{bytes / (double)MB:F2} MB";
            if (bytes >= KB) return $"{bytes / (double)KB:F2} KB";
            return $"{bytes} B";
        }
    }
}