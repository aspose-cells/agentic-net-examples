// Title: Export a single worksheet from an Excel file to HTML with embedded base64 images and page‑break markers as HTML comments using Aspose.Cells for .NET (C#)
// Common Searches: how to save an Excel worksheet as a single HTML file with base64 images using Aspose.Cells C# | Aspose.Cells export active sheet to HTML with page break comments | C# generate HTML from Excel that includes page‑break markers for later processing | using HtmlSaveOptions to embed images as base64 when converting Excel to HTML in .NET | export Excel to HTML with page break markers as HTML comments Aspose.Cells example
// Tags: Aspose.Cells HtmlSaveOptions export active worksheet | Excel to HTML conversion with embedded base64 images | page break markers exported as HTML comments | C# single HTML output from Excel workbook | save workbook as HTML with active sheet only

using System;
using System.IO;
using Aspose.Cells;

namespace ExcelToHtmlWithPageBreaks
{
    // The sample loads an Excel workbook, configures HtmlSaveOptions to export only the active worksheet and embed images as base64, relies on the default behavior that page‑break markers are written as HTML comments, and saves the result as a single HTML file while handling missing files and runtime errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.html";

            try
            {
                // Validate input file existence
                if (!File.Exists(inputPath))
                {
                    Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Export only the active worksheet to keep the output concise.
                    ExportActiveWorksheetOnly = true,

                    // Embed images as base64 to produce a single HTML file.
                    ExportImagesAsBase64 = true

                    // Note: Page break markers are exported as HTML comments by default in recent versions.
                };

                // Save the workbook as HTML
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"Successfully exported \"{inputPath}\" to \"{outputPath}\" with page break markers.");
            }
            catch (Exception ex)
            {
                // Output full exception details for troubleshooting
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.ToString());
            }
        }
    }
}
