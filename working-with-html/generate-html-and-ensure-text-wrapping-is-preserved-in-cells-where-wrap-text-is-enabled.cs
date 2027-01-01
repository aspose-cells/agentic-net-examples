// Title: Create HTML from an Excel workbook and keep cell text wrapping using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export Excel to HTML while preserving wrapped text in cells | how to retain IsTextWrapped style when saving workbook as HTML with Aspose.Cells | generate HTML file from .NET workbook with text wrap enabled in specific cells | C# Aspose.Cells HTMLSaveOptions keep cell text wrapping after export | preserve cell text wrapping in HTML output using Aspose.Cells .NET API
// Tags: export workbook to html with text wrap aspnet | aspocells istextwrapped style html | c# htmlsaveoptions keep cell wrap | apply wrap style before html export aspocells | autofit rows for wrapped cells aspocells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Saving;

namespace AsposeCellsHtmlWrapDemo
{
    // The example creates a workbook, writes a long string into cells A1 and B2, enables the IsTextWrapped style, auto‑fits the rows, and saves the workbook as HTML using HtmlSaveOptions. The generated HTML includes the necessary CSS so the cell text remains wrapped when viewed in a browser.
    class Program
    {
        static void Main(string[] args)
        {
            // Define output paths
            string outputDirectory = Path.Combine(Directory.GetCurrentDirectory(), "Output");
            string htmlPath = Path.Combine(outputDirectory, "WrappedTextDemo.html");

            try
            {
                // Ensure the output directory exists
                if (!Directory.Exists(outputDirectory))
                {
                    Directory.CreateDirectory(outputDirectory);
                }

                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // 2. Populate cells with long text
                string longText = "This is a very long piece of text that should be wrapped inside the cell when the workbook is saved as HTML. " +
                                  "It contains multiple sentences to demonstrate how the text wrapping is preserved in the generated HTML output.";

                // Example cells where wrapping is required
                Cell cellA1 = cells["A1"];
                cellA1.PutValue(longText);

                Cell cellB2 = cells["B2"];
                cellB2.PutValue(longText);

                // 3. Enable text wrapping for the cells
                Style wrapStyle = workbook.CreateStyle();
                wrapStyle.IsTextWrapped = true;

                // Apply the style to the cells
                cellA1.SetStyle(wrapStyle);
                cellB2.SetStyle(wrapStyle);

                // 4. Adjust row heights so the wrapped text is fully visible in Excel (optional but helps visual verification)
                worksheet.AutoFitRow(cellA1.Row);
                worksheet.AutoFitRow(cellB2.Row);

                // 5. Save the workbook as HTML with default options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html);
                // Ensure that the HTML contains the style for wrapped text (default behavior)
                // No extra configuration is required; Aspose.Cells writes the appropriate CSS.

                workbook.Save(htmlPath, htmlOptions);

                Console.WriteLine("HTML file generated successfully:");
                Console.WriteLine(htmlPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while generating the HTML file:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
