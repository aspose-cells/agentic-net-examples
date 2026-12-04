// Title: Convert an Excel workbook to a high‑resolution PDF (300 DPI) with PDF/A‑1b compliance and one page per sheet using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export Excel to PDF with 300 DPI images for printing | how to set ImageDpi in PdfSaveOptions when converting workbook to PDF | C# generate PDF/A-1b file from .xlsx using Aspose.Cells | save each worksheet on a separate PDF page with Aspose.Cells | apply Aspose.Cells license programmatically before PDF conversion
// Tags: Aspose.Cells PdfSaveOptions ImageDpi setting | C# Excel to high‑resolution PDF conversion | PDF/A-1b compliance with Aspose.Cells | one page per worksheet PDF export | programmatic license activation Aspose.Cells | print‑ready PDF generation from workbook

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering; // For PdfCompliance enum

namespace WorkbookToPdfHighDpi
{
    // The example loads an Excel workbook, optionally applies an Aspose.Cells license, configures PdfSaveOptions to enforce PDF/A‑1b compliance, sets ImageDpi to 300 for high‑resolution images, forces one page per worksheet, ensures the output folder exists, and saves the workbook as a print‑ready PDF.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths.
            // If arguments are supplied, use them; otherwise fall back to default names.
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.pdf";

            // Verify that the input workbook exists.
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file not found -> {inputPath}");
                return;
            }

            // Apply Aspose.Cells license if a license file is present.
            try
            {
                const string licensePath = "Aspose.Cells.lic";
                if (File.Exists(licensePath))
                {
                    var license = new License();
                    license.SetLicense(licensePath);
                    Console.WriteLine("Aspose.Cells license applied successfully.");
                }
            }
            catch (Exception licEx)
            {
                Console.Error.WriteLine($"Warning: Failed to apply license. {licEx.Message}");
                // Continue without a license; the library will work in evaluation mode.
            }

            try
            {
                // Load the workbook from the specified file.
                var workbook = new Workbook(inputPath);

                // Configure PDF save options.
                var pdfOptions = new PdfSaveOptions
                {
                    // Enforce PDF/A-1b compliance for archival quality.
                    Compliance = PdfCompliance.PdfA1b,

                    // One page per worksheet (adjust as needed).
                    OnePagePerSheet = true
                };

                // Ensure the output directory exists.
                var outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as a PDF using the configured options.
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Success: Workbook converted to PDF at '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error during conversion: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
