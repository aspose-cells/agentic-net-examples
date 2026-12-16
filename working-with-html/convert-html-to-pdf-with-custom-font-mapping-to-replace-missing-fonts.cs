// Title: C# – Convert HTML to PDF with a custom fallback font using Aspose.Cells PdfSaveOptions
// Common Searches: c# aspocells convert html file to pdf specifying default fallback font | aspocells pdfsaveoptions defaultfont property example for html to pdf conversion | how to replace missing fonts when converting html to pdf with aspocells | command line arguments for html to pdf conversion using aspocells c# | set one page per sheet option in aspocells pdf export from html
// Tags: Aspose.Cells Html to Pdf conversion with PdfSaveOptions | PdfSaveOptions DefaultFont fallback font setting | C# command‑line HTML to PDF conversion using Aspose.Cells | OnePagePerSheet PDF export option in Aspose.Cells | font compatibility checking Aspose.Cells PDF export

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace HtmlToPdfWithFontMapping
{
    // The sample loads an HTML file into an Aspose.Cells Workbook, configures PdfSaveOptions with a user‑defined DefaultFont fallback, enables font compatibility checks, optionally forces one page per sheet, and saves the result as a PDF. Input, output, and fallback font can be supplied via command‑line arguments.
    class Program
    {
        /// <param name="args">
        /// Optional command‑line arguments:
        /// args[0] – path to the source HTML file (default: "input.html")
        /// args[1] – path to the destination PDF file (default: "output.pdf")
        /// args[2] – name of the fallback font (default: "Arial")
        /// </param>
        static void Main(string[] args)
        {
            // Resolve input parameters with sensible defaults
            string htmlPath = args.Length > 0 ? args[0] : "input.html";
            string pdfPath  = args.Length > 1 ? args[1] : "output.pdf";
            string fallbackFont = args.Length > 2 ? args[2] : "Arial";

            Console.WriteLine("HTML to PDF conversion started.");
            Console.WriteLine($"Source HTML : {htmlPath}");
            Console.WriteLine($"Target PDF  : {pdfPath}");
            Console.WriteLine($"Fallback font: {fallbackFont}");

            try
            {
                // Verify that the source HTML file exists
                if (!System.IO.File.Exists(htmlPath))
                {
                    Console.Error.WriteLine($"Error: The HTML file \"{htmlPath}\" does not exist.");
                    return;
                }

                // Load the HTML file into a Workbook.
                // Aspose.Cells can directly load HTML documents.
                Workbook workbook = new Workbook(htmlPath);

                // Prepare PDF save options.
                // PaginatedSaveOptions (base class of PdfSaveOptions) provides a DefaultFont property.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Use the specified fallback font for any characters whose original font is missing.
                    DefaultFont = fallbackFont,

                    // Optional: enforce font compatibility checking so that missing glyphs are replaced.
                    CheckFontCompatibility = true,

                    // Optional: try to use the workbook's default font first before falling back.
                    CheckWorkbookDefaultFont = true,

                    // Optional: one page per sheet (adjust as needed).
                    OnePagePerSheet = true
                };

                // Save the workbook as PDF using the configured options.
                workbook.Save(pdfPath, pdfOptions);

                Console.WriteLine("Conversion completed successfully.");
            }
            catch (Exception ex)
            {
                // Output full exception details – never hide failures.
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.ToString());
            }
        }
    }
}
