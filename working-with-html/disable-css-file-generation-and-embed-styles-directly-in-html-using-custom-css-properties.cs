// Title: Export an Aspose.Cells workbook to a single HTML file with inline CSS using C#
// Common Searches: C# Aspose.Cells HtmlSaveOptions embed CSS without external stylesheet | Generate HTML from Excel with inline styles using Aspose.Cells C# | Disable separate CSS file when saving workbook to HTML with Aspose.Cells | Aspose.Cells export to single HTML file with embedded CSS and Base64 images | How to set ExportWorksheetCSSSeparately false in Aspose.Cells C#
// Tags: Aspose.Cells HtmlSaveOptions ExportWorksheetCSSSeparately false | inline CSS in Aspose.Cells HTML export | single HTML file export Aspose.Cells C# | embed images as Base64 Aspose.Cells HTML | export grid lines Aspose.Cells HTML

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The example creates a workbook, adds sample product data, applies header and currency formatting, and configures HtmlSaveOptions to embed all CSS directly in the generated HTML (ExportWorksheetCSSSeparately = false). Images are embedded as Base64 and grid lines are retained, resulting in a single HTML file (EmbeddedStyles.html) that contains all styles inline without producing an external .css file.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and fill it with sample data
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Header row
            cells["A1"].PutValue("Product");
            cells["B1"].PutValue("Price");

            // Data rows
            cells["A2"].PutValue("Apple");
            cells["B2"].PutValue(1.20);
            cells["A3"].PutValue("Banana");
            cells["B3"].PutValue(0.80);
            cells["A4"].PutValue("Cherry");
            cells["B4"].PutValue(2.50);

            // -----------------------------------------------------------------
            // 2. Apply some formatting to demonstrate embedded CSS
            // -----------------------------------------------------------------
            // Header style (bold + light gray background)
            Style headerStyle = workbook.CreateStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.ForegroundColor = Color.LightGray;
            headerStyle.Pattern = BackgroundType.Solid;
            cells["A1"].SetStyle(headerStyle);
            cells["B1"].SetStyle(headerStyle);

            // Price column: currency format
            Style priceStyle = workbook.CreateStyle();
            priceStyle.Number = 2; // "$#,##0.00"
            cells["B2"].SetStyle(priceStyle);
            cells["B3"].SetStyle(priceStyle);
            cells["B4"].SetStyle(priceStyle);

            // -----------------------------------------------------------------
            // 3. Configure HTML save options to embed all CSS directly in the HTML
            // -----------------------------------------------------------------
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                // Do NOT generate a separate CSS file; embed styles in <style> tag
                ExportWorksheetCSSSeparately = false,

                // Optional: embed images as Base64 to keep everything in one file
                ExportImagesAsBase64 = true,

                // Keep grid lines visible for clarity
                ExportGridLines = true
            };

            // -----------------------------------------------------------------
            // 4. Save the workbook as a single HTML file with embedded styles
            // -----------------------------------------------------------------
            string outputFile = "EmbeddedStyles.html";
            workbook.Save(outputFile, htmlOptions);

            Console.WriteLine($"HTML file successfully saved to: {Path.GetFullPath(outputFile)}");
            Console.WriteLine("All CSS is embedded directly in the HTML file (no external .css generated).");
        }
        catch (Exception ex)
        {
            // -----------------------------------------------------------------
            // 5. Report any errors – do NOT hide failures
            // -----------------------------------------------------------------
            Console.Error.WriteLine("An error occurred while exporting to HTML:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
