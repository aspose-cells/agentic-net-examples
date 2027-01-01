// Title: Convert an Excel workbook to HTML with visible gridlines using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export worksheet to HTML with gridlines | How to enable grid lines when saving Excel as HTML using Aspose.Cells | Aspose.Cells HtmlSaveOptions ExportGridLines example in .NET | Save only active worksheet to HTML while including hidden sheets with Aspose.Cells | Generate HTML from .xlsx preserving grid lines in C#
// Tags: Aspose.Cells HtmlSaveOptions ExportGridLines | export active worksheet only HtmlSaveOptions | include hidden worksheets Html export | Aspose.Cells SaveFormat.Html usage | C# convert .xlsx to HTML with gridlines

using System;
using System.IO;
using Aspose.Cells;

namespace ExportGridLinesToHtml
{
    // The sample loads an existing .xlsx file, configures HtmlSaveOptions to turn on ExportGridLines, export only the active sheet, and include hidden worksheets, then saves the workbook as an HTML file using SaveFormat.Html while handling missing files and creating the output directory.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input workbook and output HTML file.
            // Adjust these paths as needed for your environment.
            string inputWorkbookPath = "input.xlsx";
            string outputHtmlPath = "output.html";

            // Verify that the input file exists to avoid FileNotFoundException.
            if (!File.Exists(inputWorkbookPath))
            {
                Console.WriteLine($"Input file not found: {inputWorkbookPath}");
                return;
            }

            try
            {
                // Load the workbook from the specified file.
                Workbook workbook = new Workbook(inputWorkbookPath);

                // Configure HTML save options to export grid lines.
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    ExportGridLines = true,               // Show grid lines in the generated HTML.
                    ExportActiveWorksheetOnly = true,     // Export only the active worksheet.
                    ExportHiddenWorksheet = true          // Include hidden worksheets if any.
                };

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputHtmlPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as an HTML file using the configured options.
                workbook.Save(outputHtmlPath, htmlOptions);

                Console.WriteLine("Workbook successfully converted to HTML with gridlines.");
                Console.WriteLine($"Input : {inputWorkbookPath}");
                Console.WriteLine($"Output: {outputHtmlPath}");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing.
                Console.WriteLine("An error occurred while exporting the workbook to HTML:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
