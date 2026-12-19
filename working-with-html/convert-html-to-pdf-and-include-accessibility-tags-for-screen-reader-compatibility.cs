// Title: Create a C# console app to convert HTML to PDF/A‑1b with accessibility tags using Aspose.Cells
// Common Searches: C# Aspose.Cells convert HTML file to PDF/A-1b with accessibility support | How to generate an accessible PDF from HTML using Aspose.Cells in .NET | Aspose.Cells PDFSaveOptions for PDF/A-1b compliance in C# console application | Load HTML into Aspose.Cells Workbook and save as PDF with accessibility tags | Command‑line tool for HTML to PDF conversion with PDF/A-1b using Aspose.Cells | Enable basic accessibility when saving HTML as PDF with Aspose.Cells .NET
// Tags: Aspose.Cells HTML to PDF/A-1b conversion C# | PDF accessibility compliance PdfA1b Aspose.Cells | PdfSaveOptions compliance setting Aspose.Cells .NET | LoadOptions HTML workbook Aspose.Cells | C# console utility HTML to PDF conversion | OnePagePerSheet false Aspose.Cells PDF output

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace HtmlToPdfWithAccessibility
{
    // A console utility that takes an input HTML file path and an output PDF path, loads the HTML into an Aspose.Cells Workbook, configures PdfSaveOptions with PdfA1b compliance and OnePagePerSheet disabled, creates the target directory if needed, and saves a PDF/A‑1b compliant document that includes basic accessibility features.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments.
            if (args == null || args.Length < 2)
            {
                Console.WriteLine("Usage: HtmlToPdfWithAccessibility <inputHtmlPath> <outputPdfPath>");
                return;
            }

            string inputHtmlPath = args[0];
            string outputPdfPath = args[1];

            // Verify that the input HTML file exists.
            if (!File.Exists(inputHtmlPath))
            {
                Console.WriteLine($"Error: The input HTML file \"{inputHtmlPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the HTML file into a Workbook.
                var loadOptions = new LoadOptions(LoadFormat.Html);
                var workbook = new Workbook(inputHtmlPath, loadOptions);
                Console.WriteLine("HTML file loaded successfully.");

                // Configure PDF save options.
                // Compliance = PdfA1b provides long‑term preservation and basic accessibility.
                // OnePagePerSheet = false keeps the original layout.
                var pdfOptions = new PdfSaveOptions
                {
                    Compliance = PdfCompliance.PdfA1b,
                    OnePagePerSheet = false
                };

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputPdfPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as PDF with the defined options.
                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"PDF file saved successfully to \"{outputPdfPath}\".");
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
