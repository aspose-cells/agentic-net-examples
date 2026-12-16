// Title: Convert HTML to PDF/A‑1b with Aspose.Cells in C# (command‑line utility)
// Common Searches: c# command line tool to convert html file to pdf/a-1b using aspose.cells | how to generate pdf/a‑1b compliant pdf from html with aspose.cells in .net | aspnet convert html to pdf/a‑1b workbook save options example | embed windows fonts for pdf/a compliance using aspose.cells c# | set one page per worksheet when saving workbook as pdf/a‑1b in c#
// Tags: Aspose.Cells HtmlLoadOptions workbook creation | PdfSaveOptions compliance PdfA1b setting | standard Windows font embedding PDF/A Aspose.Cells | one page per sheet PDF export | command line html to pdf conversion c#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace HtmlToPdfA1b
{
    // A C# console program that accepts an HTML file path, loads it into an Aspose.Cells Workbook via HtmlLoadOptions, configures PdfSaveOptions for PDF/A‑1b compliance (including standard Windows font embedding and one page per worksheet), and saves the result as a PDF/A‑1b file to a specified or default location, creating output directories as needed and handling errors gracefully.
    class Program
    {
        /// <param name="args">
        /// args[0] – path to the source HTML file (required).<br/>
        /// args[1] – path to the destination PDF file (optional). If omitted, the PDF will be saved as "output.pdf" in the current directory.
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                // Validate input arguments
                if (args == null || args.Length == 0)
                {
                    Console.WriteLine("Usage: HtmlToPdfA1b <inputHtmlPath> [outputPdfPath]");
                    return;
                }

                string htmlPath = args[0];
                if (!File.Exists(htmlPath))
                {
                    Console.WriteLine($"Error: The HTML file \"{htmlPath}\" does not exist.");
                    return;
                }

                // Determine output PDF path
                string pdfPath = args.Length > 1 ? args[1] : Path.Combine(Directory.GetCurrentDirectory(), "output.pdf");

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(pdfPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Load HTML into a workbook using the constructor that accepts a file path and load options
                HtmlLoadOptions loadOptions = new HtmlLoadOptions(); // customize if needed
                Workbook workbook = new Workbook(htmlPath, loadOptions);

                // Configure PDF save options for PDF/A‑1b compliance
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    Compliance = PdfCompliance.PdfA1b,   // PDF/A‑1b compliance
                    OnePagePerSheet = true,             // optional: one page per worksheet
                    EmbedStandardWindowsFonts = true    // required for PDF/A compliance
                };

                // Save the workbook as PDF/A‑1b
                workbook.Save(pdfPath, pdfOptions);

                Console.WriteLine($"HTML file \"{htmlPath}\" successfully converted to PDF/A‑1b at \"{pdfPath}\".");
            }
            catch (Exception ex)
            {
                // Output full exception details for troubleshooting
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}
