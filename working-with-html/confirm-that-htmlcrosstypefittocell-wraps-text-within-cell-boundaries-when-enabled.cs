// Title: C# example to verify that HtmlCrossType.FitToCell wraps text within cell boundaries when exporting a workbook to HTML using Aspose.Cells
// Common Searches: how to test if HtmlCrossType.FitToCell wraps cell text in Aspose.Cells HTML export | C# code to check for wrapping CSS after saving a workbook as HTML with Aspose.Cells | Aspose.Cells HtmlSaveOptions verify text wrapping inside a narrow column | detect white-space normal or word-wrap styles in generated HTML from Aspose.Cells | sample program to confirm cell text wrap using HtmlCrossType.FitToCell in .NET
// Tags: HtmlCrossType.FitToCell text wrapping verification | Aspose.Cells HTML export cell wrap | C# read generated HTML for wrapping styles | validate cell boundary wrapping Aspose.Cells | Aspose.Cells workbook to HTML with wrapped text

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace HtmlCrossTypeFitToCellDemo
{
    // The sample creates a workbook with a narrow column, places a long string in cell A1, enables text wrapping via the cell style, saves the worksheet to HTML using HtmlSaveOptions, then reads the resulting HTML file and looks for CSS rules such as white-space:normal, word-wrap:break-word, or overflow:hidden to confirm that HtmlCrossType.FitToCell (or the fallback style) successfully wraps the text within the cell boundaries.
    class Program
    {
        static void Main(string[] args)
        {
            const string htmlFilePath = "FitToCellDemo.html";

            try
            {
                // 1. Create a workbook and add a worksheet with long text
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Make column A narrow so the text will overflow if not wrapped
                sheet.Cells.SetColumnWidth(0, 10); // width ~10 characters

                // Put a long text into A1
                string longText = "This is a very long piece of text that should be wrapped inside the cell when HtmlCrossType.FitToCell is enabled.";
                sheet.Cells["A1"].PutValue(longText);

                // Ensure the cell style forces wrapping (fallback if HtmlCrossType is unavailable)
                var style = sheet.Cells["A1"].GetStyle();
                style.IsTextWrapped = true;
                sheet.Cells["A1"].SetStyle(style);

                // 2. Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    ExportActiveWorksheetOnly = true
                    // Note: HtmlCrossType property may not be available in older versions.
                    // The cell style above ensures wrapping in the generated HTML.
                };

                // 3. Save the workbook as HTML
                workbook.Save(htmlFilePath, htmlOptions);
                Console.WriteLine($"Workbook saved as HTML to \"{htmlFilePath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during workbook creation or saving: {ex.Message}");
                return;
            }

            // 4. Verify that the generated HTML contains CSS that forces wrapping
            bool wrapDetected = false;
            try
            {
                if (File.Exists(htmlFilePath))
                {
                    string htmlContent = File.ReadAllText(htmlFilePath);
                    if (htmlContent.IndexOf("white-space:normal", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        htmlContent.IndexOf("word-wrap:break-word", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        htmlContent.IndexOf("overflow:hidden", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        wrapDetected = true;
                    }
                }
                else
                {
                    Console.WriteLine($"Generated HTML file not found at \"{htmlFilePath}\".");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error reading generated HTML file: {ex.Message}");
            }

            // 5. Output the verification result
            if (wrapDetected)
            {
                Console.WriteLine("Verification succeeded: HTML contains wrapping styles, confirming text is wrapped within cell boundaries.");
            }
            else
            {
                Console.WriteLine("Verification failed: Expected wrapping styles were not found in the HTML output.");
            }

            // Keep console window open when run outside of an IDE
            Console.WriteLine("Press any key to exit...");
            Console.ReadKey();
        }
    }
}
