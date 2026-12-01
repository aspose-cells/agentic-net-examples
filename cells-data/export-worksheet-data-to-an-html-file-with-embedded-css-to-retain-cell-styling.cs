// Title: Export an Excel worksheet to a self‑contained HTML file with embedded CSS using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells export worksheet to HTML with inline CSS | How to generate a single HTML file from Excel using Aspose.Cells .NET | Save Excel workbook as HTML with embedded styles and Base64 images in C# | Aspose.Cells HtmlSaveOptions ExportWorksheetCSSSeparately false example | Create self‑contained HTML from Excel without external CSS files using Aspose.Cells
// Tags: Aspose.Cells inline CSS HTML export | Aspose.Cells Base64 image embedding in HTML | Aspose.Cells preserve grid lines HTML output | Aspose.Cells self-contained HTML generation | Aspose.Cells HtmlSaveOptions configuration C#

using System;
using System.IO;
using Aspose.Cells;

namespace ExportWorksheetToHtml
{
    // The sample loads an Excel workbook, configures HtmlSaveOptions to embed worksheet CSS directly in the generated HTML (ExportWorksheetCSSSeparately = false), embed images as Base64 strings, keep grid lines visible, and avoid full‑path links, then saves the workbook as a self‑contained HTML file and reports success or any errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source Excel workbook.
            // Change this path to point to a real file on your machine.
            string inputPath = "input.xlsx";

            // Path where the HTML output will be written.
            string outputPath = "output.html";

            try
            {
                // Verify that the input file exists.
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: The input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Create HTML save options.
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    // When false, CSS for the worksheet is written directly into a <style> block
                    // inside the generated HTML file, ensuring the styling is embedded.
                    ExportWorksheetCSSSeparately = false,

                    // Export images (e.g., charts, pictures) as Base64 strings so that the HTML
                    // remains self‑contained and does not reference external image files.
                    ExportImagesAsBase64 = true,

                    // Keep grid lines visible – optional, but often desired for a faithful visual.
                    ExportGridLines = true,

                    // Do not generate full file system paths for linked resources.
                    IsFullPathLink = false
                };

                // Save the workbook to HTML using the configured options.
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"Successfully exported \"{inputPath}\" to \"{outputPath}\" with embedded CSS.");
            }
            catch (Exception ex)
            {
                // Any exception (e.g., file access, licensing, unsupported features) is reported.
                Console.WriteLine("An error occurred during the export process:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
