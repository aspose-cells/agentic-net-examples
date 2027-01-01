// Title: How to export an Aspose.Cells workbook to HTML with external CSS and verify no inline style attributes in C#
// Common Searches: C# Aspose.Cells export workbook to HTML with separate CSS file | Check generated HTML for inline style attributes using Aspose.Cells in .NET | Aspose.Cells HtmlSaveOptions to disable inline styles when saving as HTML | Validate that Aspose.Cells HTML output contains no style="" attributes in C# | Save Excel workbook as self‑contained HTML with Base64 images and no inline CSS using Aspose.Cells
// Tags: Aspose.Cells HtmlSaveOptions external CSS | C# export workbook to HTML without inline styles | verify absence of style attributes in generated HTML | embed images as Base64 in Aspose.Cells HTML output | self‑contained HTML export from Excel using Aspose.Cells

using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;

namespace AsposeCellsHtmlInlineStyleCheck
{
    // The example creates a sample workbook, applies header formatting, and saves it as HTML using Aspose.Cells HtmlSaveOptions configured to place CSS in a separate block and embed images as Base64. After saving, the program reads the HTML file and checks for any "style=" attributes, reporting success when no inline styles are found.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Create a sample workbook with some formatted cells.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Populate data
            cells["A1"].PutValue("Product");
            cells["B1"].PutValue("Price");
            cells["A2"].PutValue("Apple");
            cells["B2"].PutValue(1.23);
            cells["A3"].PutValue("Banana");
            cells["B3"].PutValue(0.99);
            cells["A4"].PutValue("Cherry");
            cells["B4"].PutValue(2.50);

            // Apply some formatting that would normally generate inline styles
            Style headerStyle = workbook.CreateStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.ForegroundColor = Color.LightGray;
            headerStyle.Pattern = BackgroundType.Solid;
            cells["A1"].SetStyle(headerStyle);
            cells["B1"].SetStyle(headerStyle);

            // -----------------------------------------------------------------
            // 2. Save the workbook as HTML with CSS separated (no inline styles).
            // -----------------------------------------------------------------
            string outputHtmlPath = Path.Combine(Directory.GetCurrentDirectory(), "SampleOutput.html");

            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                // Export CSS to a separate <style> block instead of inline attributes.
                ExportWorksheetCSSSeparately = false,
                // Export images as Base64 strings so we don't need external files.
                ExportImagesAsBase64 = true,
                // Keep the HTML self‑contained for the demo.
                ExportActiveWorksheetOnly = true,
                // Ensure hidden worksheets are not exported (not relevant for this demo).
                ExportHiddenWorksheet = false
            };

            try
            {
                workbook.Save(outputHtmlPath, htmlOptions);
                Console.WriteLine($"HTML file saved to: {outputHtmlPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error while saving HTML: " + ex.Message);
                return;
            }

            // -----------------------------------------------------------------
            // 3. Verify that no element contains a "style" attribute (i.e., no inline CSS).
            // -----------------------------------------------------------------
            if (!File.Exists(outputHtmlPath))
            {
                Console.WriteLine("HTML file was not created.");
                return;
            }

            string htmlContent;
            try
            {
                htmlContent = File.ReadAllText(outputHtmlPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error while reading HTML file: " + ex.Message);
                return;
            }

            // Simple check for the presence of a style attribute.
            if (htmlContent.IndexOf("style=", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                Console.WriteLine("Failure: Inline style attributes were found in the generated HTML.");
            }
            else
            {
                Console.WriteLine("Success: No inline style attributes were found in the generated HTML.");
            }

            // -----------------------------------------------------------------
            // 4. (Optional) Clean up – delete the generated HTML file.
            // -----------------------------------------------------------------
            // Uncomment the following line if you want the demo to remove the file after execution.
            // File.Delete(outputHtmlPath);
        }
    }
}
