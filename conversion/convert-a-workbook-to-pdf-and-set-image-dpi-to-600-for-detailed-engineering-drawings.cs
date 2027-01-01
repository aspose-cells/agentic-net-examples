// Title: Convert an Excel workbook to PDF with 600 DPI images using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set image DPI to 600 when saving workbook as PDF | How to export Excel to PDF with high‑resolution raster images using PdfSaveOptions | C# convert .xlsx to PDF with one page per sheet and 600 DPI images | Set image resample DPI in Aspose.Cells PDF conversion for engineering drawings | Increase image quality in PDF generated from Excel with Aspose.Cells
// Tags: Aspose.Cells PdfSaveOptions SetImageResample 600 DPI | Excel to PDF high resolution images Aspose | C# workbook conversion to PDF one page per sheet | Aspose.Cells image DPI configuration | PDF export raster image resampling Aspose

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorkbookToPdfDpi600
{
    // The example validates command‑line arguments, loads an Excel workbook with Aspose.Cells, configures PdfSaveOptions to place each worksheet on a separate page, sets raster image resolution to 600 DPI via SetImageResample, and saves the workbook as a PDF while handling errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: WorkbookToPdfDpi600 <inputWorkbookPath> <outputPdfPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Ensure the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file not found at '{inputPath}'.");
                return;
            }

            try
            {
                // Load the workbook (supports .xls, .xlsx, .xlsb, etc.)
                Workbook workbook = new Workbook(inputPath);

                // Create PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Keep each worksheet on a separate page for easier navigation
                    OnePagePerSheet = true
                };

                // Set image DPI for charts, pictures, and other rasterized content.
                // The SetImageResample method defines the desired PPI and JPEG quality.
                pdfOptions.SetImageResample(600, 100); // 600 DPI, 100% JPEG quality

                // Save the workbook as PDF with the specified options
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine("Workbook successfully converted to PDF.");
                Console.WriteLine($"Input : {inputPath}");
                Console.WriteLine($"Output: {outputPath}");
                Console.WriteLine("Image DPI set to: 600");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
