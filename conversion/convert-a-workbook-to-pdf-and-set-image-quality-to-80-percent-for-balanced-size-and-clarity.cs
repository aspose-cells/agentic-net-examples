// Title: How to convert an Excel workbook to PDF with 80% JPEG image quality in C# using Aspose.Cells
// Common Searches: C# Aspose.Cells set JPEG quality to 80 when saving workbook as PDF | reduce PDF file size from Excel conversion by adjusting image quality with Aspose.Cells | Aspose.Cells PdfSaveOptions SetImageResample 96 DPI 80% quality example | convert Excel to PDF with balanced image clarity using Aspose.Cells .NET | command line tool to convert Excel to PDF with custom image quality using Aspose.Cells
// Tags: Aspose.Cells PdfSaveOptions SetImageResample | Excel to PDF conversion with image quality control | C# workbook.Save PDF with JPEG quality | adjust PDF image DPI Aspose.Cells | disable one page per sheet Aspose.Cells PDF

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookToPdfConverter
{
    // The sample loads an Excel workbook, configures PdfSaveOptions to disable one‑page‑per‑sheet, applies a 96 DPI image resample with 80 % JPEG quality via SetImageResample, and saves the workbook as a PDF, handling missing files and runtime errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: WorkbookToPdfConverter <inputWorkbookPath> <outputPdfPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Ensure the input workbook exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file not found – {inputPath}");
                return;
            }

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook: {inputPath}");

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Keep one page per worksheet (set to false for continuous pages)
                    OnePagePerSheet = false
                };

                // Set image resampling: 96 DPI with 80% JPEG quality
                pdfOptions.SetImageResample(96, 80);

                // Save the workbook as PDF with the configured options
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"Workbook successfully converted to PDF with 80% image quality: {outputPath}");
            }
            catch (Exception ex)
            {
                // Output detailed error information
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
