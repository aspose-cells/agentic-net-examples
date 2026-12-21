// Title: Generate plain HTML from an Excel workbook by removing all conditional formatting with Aspose.Cells for .NET (C#)
// Common Searches: c# aspnet remove conditional formatting before exporting Excel to HTML with Aspose.Cells | how to disable conditional formatting export when saving a workbook as HTML using Aspose.Cells | Aspose.Cells HtmlSaveOptions to create plain HTML without conditional formats | export only the active worksheet to HTML with grid lines and base64 images in C# | clear worksheet ConditionalFormattings collection Aspose.Cells prior to HTML conversion
// Tags: aspocells html export without conditional formats | htmlsaveoptions embed images as base64 | export active worksheet only aspocells | gridlines inclusion htmlsaveoptions aspocells | strip worksheet conditional formats aspocells c#

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlExport
{
    // The example loads an Excel file, clears every worksheet's ConditionalFormattings collection to eliminate conditional formatting, configures HtmlSaveOptions (export active sheet only, include grid lines, embed images as Base64), and saves the result as a self‑contained plain HTML file in the specified output folder.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: AsposeCellsHtmlExport <inputWorkbookPath> <outputFolder>");
                return;
            }

            string inputPath = args[0];
            string outputFolder = args[1];

            // Verify input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file not found – \"{inputPath}\"");
                return;
            }

            // Ensure output folder exists
            try
            {
                Directory.CreateDirectory(outputFolder);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: Could not create output folder \"{outputFolder}\". {ex.Message}");
                return;
            }

            Workbook workbook;
            try
            {
                // Load the workbook
                workbook = new Workbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook: {ex.Message}");
                return;
            }

            // Remove all conditional formatting to get a plain visual representation
            try
            {
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // In newer Aspose.Cells versions the collection is accessed via ConditionalFormattings
                    sheet.ConditionalFormattings.Clear();
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error clearing conditional formatting: {ex.Message}");
                // Continue – conditional formatting may not be critical
            }

            // Configure HTML save options
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                // Export only the active worksheet (optional)
                ExportActiveWorksheetOnly = true,

                // Export grid lines for better readability
                ExportGridLines = true,

                // Embed images as Base64 to keep HTML self‑contained
                ExportImagesAsBase64 = true
            };

            // Determine output HTML file name
            string workbookName = Path.GetFileNameWithoutExtension(inputPath);
            string outputHtmlPath = Path.Combine(outputFolder, $"{workbookName}.html");

            // Save the workbook as HTML
            try
            {
                workbook.Save(outputHtmlPath, htmlOptions);
                Console.WriteLine($"Successfully exported \"{inputPath}\" to HTML:");
                Console.WriteLine($"  HTML file: {outputHtmlPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during HTML conversion:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
