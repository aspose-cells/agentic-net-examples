// Title: Export a workbook to HTML with Aspose.Cells in C# and verify that leading apostrophes are preserved in cell output
// Common Searches: C# Aspose.Cells export to HTML keep leading apostrophe in cell value | how to display a leading single quote in HTML generated from Excel using Aspose.Cells | verify apostrophe rendering after saving workbook as HTML with Aspose.Cells | Aspose.Cells HtmlSaveOptions preserve text format for cells starting with apostrophe | check HTML output for &#39; or &apos; representation of leading apostrophe in Aspose.Cells
// Tags: Aspose.Cells HTML rendering apostrophe handling | HtmlSaveOptions text number format usage | C# verify leading apostrophe in HTML output | Excel cell leading apostrophe preservation Aspose.Cells | set cell style number format 49 Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsHtmlApostropheDemo
{
    // The example creates a workbook, writes a value that begins with two apostrophes to force a visible leading quote, applies a text number format (style number 49) to the cell, saves the workbook as HTML using HtmlSaveOptions, then reads the generated HTML file and checks for the presence of the leading apostrophe represented as a literal quote, &#39;, or &apos;, reporting success or failure.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare output directory
                // -----------------------------------------------------------------
                string outputDir = Path.Combine(Directory.GetCurrentDirectory(), "output");
                Directory.CreateDirectory(outputDir);

                // Paths for the generated files
                string htmlPath = Path.Combine(outputDir, "WorkbookWithApostrophe.html");

                // -----------------------------------------------------------------
                // 2. Create a workbook and add a cell that starts with an apostrophe
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // In Excel a leading apostrophe is used to force text.
                // To have the apostrophe appear in the displayed value we need to
                // store two apostrophes. Excel will render a single apostrophe.
                string cellValue = "''LeadingApostrophe";

                // Put the value into A1
                sheet.Cells["A1"].PutValue(cellValue);

                // Ensure the cell is treated as Text so the apostrophe is not stripped
                Style textStyle = workbook.CreateStyle();
                textStyle.Number = 49; // Text format
                sheet.Cells["A1"].SetStyle(textStyle);

                // -----------------------------------------------------------------
                // 3. Save the workbook as HTML
                // -----------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Export grid lines for visual clarity (optional)
                    ExportGridLines = true,
                    // Keep the HTML simple – embed images as base64 (not needed here)
                    ExportImagesAsBase64 = true
                };

                workbook.Save(htmlPath, htmlOptions);
                Console.WriteLine($"Workbook saved as HTML to: {htmlPath}");

                // -----------------------------------------------------------------
                // 4. Verify that the leading apostrophe appears in the generated HTML
                // -----------------------------------------------------------------
                string htmlContent = File.ReadAllText(htmlPath);

                // The HTML renderer may encode the apostrophe as:
                //   - a literal single quote (')
                //   - &#39;
                //   - &apos;
                // We check for any of these representations.
                bool containsApostrophe =
                    htmlContent.Contains("'LeadingApostrophe") ||
                    htmlContent.Contains("&#39;LeadingApostrophe") ||
                    htmlContent.Contains("&apos;LeadingApostrophe");

                if (containsApostrophe)
                {
                    Console.WriteLine("Verification SUCCESS: The leading apostrophe is present in the HTML output.");
                }
                else
                {
                    Console.WriteLine("Verification FAILURE: The leading apostrophe was NOT found in the HTML output.");
                    Console.WriteLine("HTML snippet around the first <td> element:");
                    // Show a small snippet for debugging
                    int tdIndex = htmlContent.IndexOf("<td", StringComparison.OrdinalIgnoreCase);
                    if (tdIndex >= 0)
                    {
                        int endIndex = htmlContent.IndexOf("</td>", tdIndex, StringComparison.OrdinalIgnoreCase);
                        if (endIndex > tdIndex)
                        {
                            string snippet = htmlContent.Substring(tdIndex, endIndex - tdIndex + 5);
                            Console.WriteLine(snippet);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
