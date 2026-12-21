// Title: Convert HTML to PDF with 300 DPI using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells convert HTML file to PDF with 300 DPI resolution | How to set DefaultImageResolution to 300 DPI when saving PDF from HTML in Aspose.Cells | Aspose.Cells export HTML workbook to PDF/A-1b with high‑resolution graphics | Save HTML workbook as PDF using Aspose.Cells and specify custom DPI in C# | Command‑line tool example for HTML to PDF conversion with DPI control in Aspose.Cells
// Tags: HTML to PDF conversion DPI Aspose.Cells | DefaultImageResolution 300 DPI | PdfSaveOptions PDF/A-1b compliance | LoadOptions LoadFormat.Html | OnePagePerSheet worksheet PDF output

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace HtmlToPdfConverter
{
    // A C# console app that validates input arguments, loads an HTML file into an Aspose.Cells Workbook using LoadOptions with LoadFormat.Html, sets the workbook's DefaultImageResolution to 300 DPI for high‑quality graphics, configures PdfSaveOptions for PDF/A‑1b compliance and one page per sheet, ensures the output directory exists, and saves the workbook as a PDF file while handling errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: HtmlToPdfConverter <inputHtmlPath> <outputPdfPath>");
                return;
            }

            string inputHtmlPath = args[0];
            string outputPdfPath = args[1];

            // Verify that the input file exists
            if (!File.Exists(inputHtmlPath))
            {
                Console.WriteLine($"Error: Input HTML file not found: {inputHtmlPath}");
                return;
            }

            try
            {
                // Load the HTML file into a workbook.
                // LoadOptions with LoadFormat.Html ensures the file is interpreted as HTML.
                var loadOptions = new LoadOptions(LoadFormat.Html);
                var workbook = new Workbook(inputHtmlPath, loadOptions);

                // Set high‑resolution image rendering (300 DPI) for PDF output.
                workbook.Settings.DefaultImageResolution = 300;

                // Configure PDF save options.
                var pdfOptions = new PdfSaveOptions
                {
                    Compliance = PdfCompliance.PdfA1b, // Optional: enforce PDF/A‑1b compliance
                    OnePagePerSheet = true               // Optional: each worksheet on a separate page
                };

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPdfPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as PDF with the specified options.
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"HTML file successfully converted to PDF at: {outputPdfPath}");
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
