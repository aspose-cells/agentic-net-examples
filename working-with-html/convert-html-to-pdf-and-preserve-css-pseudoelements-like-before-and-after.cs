// Title: Convert an HTML file to PDF with CSS ::before/::after support using Aspose.Cells for .NET (C#)
// Common Searches: how to use Aspose.Cells HtmlLoadOptions to keep CSS pseudo‑elements when converting HTML to PDF in C# | C# Aspose.Cells PDF/A‑1b generation from HTML while preserving ::before and ::after styles | convert HTML to PDF with Aspose.Cells and retain CSS pseudo‑elements | Aspose.Cells console application arguments for HTML to PDF conversion in .NET | save HTML workbook as PDF with one page per sheet using Aspose.Cells
// Tags: HtmlLoadOptions pseudo‑element handling | PdfSaveOptions PDF/A‑1b generation | C# Aspose.Cells HTML to PDF workflow | single worksheet PDF output one page per sheet | preserve CSS ::before ::after in PDF conversion

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering; // Required for PdfCompliance enum

namespace HtmlToPdfWithPseudoElements
{
    // A C# console program that loads an HTML file into an Aspose.Cells Workbook with HtmlLoadOptions (automatically processing CSS ::before and ::after pseudo‑elements), configures PdfSaveOptions for PDF/A‑1b compliance and one page per sheet, ensures the output directory exists, and saves the result as a PDF.
    class Program
    {
        /// <param name="args">
        /// args[0] – path to the source HTML file (required)
        /// args[1] – path to the destination PDF file (optional, defaults to "output.pdf" in the same folder)
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length == 0)
                {
                    Console.WriteLine("Usage: HtmlToPdfWithPseudoElements <input.html> [output.pdf]");
                    return;
                }

                string htmlPath = args[0];
                if (!File.Exists(htmlPath))
                {
                    Console.WriteLine($"Error: HTML file not found at '{htmlPath}'.");
                    return;
                }

                string pdfPath = args.Length > 1
                    ? args[1]
                    : Path.Combine(
                        Path.GetDirectoryName(htmlPath) ?? Environment.CurrentDirectory,
                        Path.GetFileNameWithoutExtension(htmlPath) + ".pdf");

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(pdfPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Load the HTML into a workbook.
                // HtmlLoadOptions enables the HTML parser; pseudo‑elements are handled automatically.
                HtmlLoadOptions loadOptions = new HtmlLoadOptions();

                Console.WriteLine($"Loading HTML file '{htmlPath}'...");
                Workbook workbook = new Workbook(htmlPath, loadOptions);

                // Configure PDF save options – you can adjust compliance, page size, etc.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example: generate PDF/A‑1b compliant file (optional)
                    Compliance = PdfCompliance.PdfA1b,
                    // One page per worksheet (the HTML is loaded into a single worksheet)
                    OnePagePerSheet = true
                };

                Console.WriteLine($"Saving PDF to '{pdfPath}'...");
                workbook.Save(pdfPath, pdfOptions);

                Console.WriteLine("Conversion completed successfully.");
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
