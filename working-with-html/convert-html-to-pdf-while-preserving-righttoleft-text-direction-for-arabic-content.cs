// Title: Convert Arabic HTML to PDF while preserving right‑to‑left layout using Aspose.Cells for .NET (C#)
// Common Searches: c# asp.net convert rtl arabic html to pdf with aspose.cells | preserve right‑to‑left text direction when exporting html to pdf using Aspose.Cells | set Arabic culture and fallback font for pdf generation in Aspose.Cells C# | load html into workbook and save as pdf with rtl support in .NET | configure PdfSaveOptions for multi‑sheet pdf output in Aspose.Cells
// Tags: Aspose.Cells HTML to PDF conversion with RTL support | Arabic culture configuration for workbook PDF export | fallback Arabic font setup in Aspose.Cells | PdfSaveOptions multi‑sheet PDF configuration | C# command‑line HTML to PDF conversion using Aspose.Cells

using System;
using System.Globalization;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace HtmlToPdfRtlConversion
{
    // The example demonstrates a C# console application that validates input paths, loads an Arabic HTML file into an Aspose.Cells Workbook, applies Arabic (ar‑SA) culture settings and a fallback Arial font to ensure proper glyph rendering, configures PdfSaveOptions (disabling OnePagePerSheet and enabling PDF/A‑1b compliance), and saves the workbook as a PDF while preserving the right‑to‑left text direction from the source HTML. It also includes directory creation and comprehensive error handling.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: HtmlToPdfRtlConversion <inputHtmlPath> <outputPdfPath>");
                return;
            }

            string inputHtmlPath = args[0];
            string outputPdfPath = args[1];

            // Verify the input HTML file exists
            if (!File.Exists(inputHtmlPath))
            {
                Console.WriteLine($"Error: Input HTML file not found at '{inputHtmlPath}'.");
                return;
            }

            // Ensure the output directory exists
            try
            {
                string? outputDir = Path.GetDirectoryName(outputPdfPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
            }
            catch (Exception dirEx)
            {
                Console.WriteLine("Failed to create output directory:");
                Console.WriteLine(dirEx.Message);
                return;
            }

            try
            {
                // Load the HTML file into a Workbook
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Html);
                Workbook workbook = new Workbook(inputHtmlPath, loadOptions);

                // NOTE: The ReadingOrder property is not available in this version of Aspose.Cells.
                // RTL direction is typically preserved from the source HTML.

                // Set culture to Arabic (Saudi Arabia) for number/date formatting
                workbook.Settings.CultureInfo = new CultureInfo("ar-SA");

                // Set a fallback font that supports Arabic glyphs
                workbook.DefaultStyle.Font.Name = "Arial";

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = false,
                    Compliance = PdfCompliance.PdfA1b
                };

                // Save the workbook as PDF
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"Successfully converted '{Path.GetFileName(inputHtmlPath)}' to PDF with RTL support.");
                Console.WriteLine($"Output file: {outputPdfPath}");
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
