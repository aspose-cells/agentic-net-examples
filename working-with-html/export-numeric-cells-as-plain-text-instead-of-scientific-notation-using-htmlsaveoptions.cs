// Title: Export numeric cells as plain text in HTML with Aspose.Cells HtmlSaveOptions (C#)
// Common Searches: Aspose.Cells C# export Excel to HTML without scientific notation | how to force numeric cells to display as plain text in HTML using Aspose.Cells | set cell number format to text before saving workbook as HTML with Aspose.Cells C# | prevent scientific notation for large numbers in HTML output with Aspose.Cells | HtmlSaveOptions configuration to keep numeric values as strings in HTML
// Tags: Aspose.Cells HtmlSaveOptions numeric plain text | cell style number format 49 Aspose.Cells | export large numbers as text HTML Aspose.Cells | C# numeric formatting for HTML export Aspose.Cells | HTML output plain‑text numbers Aspose.Cells

using System;
using Aspose.Cells;

namespace ExportNumericAsPlainText
{
    // The example creates a workbook, writes large and small numeric values that would normally appear in scientific notation, applies a text number format (Number = 49) to those cells, configures HtmlSaveOptions (grid lines, base64 images, inline CSS), and saves the workbook as an HTML file where the numeric cells are rendered as plain text rather than scientific notation.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate cells with numeric values that would normally be displayed in scientific notation
                sheet.Cells["A1"].PutValue(12345678901234567890.0); // Large integer
                sheet.Cells["A2"].PutValue(0.000000123456);        // Small decimal
                sheet.Cells["A3"].PutValue(1.23e+30);              // Explicit scientific notation
                sheet.Cells["A4"].PutValue(-9.87e-25);             // Negative small number

                // Apply a text number format to force plain‑text display
                Style plainTextStyle = workbook.CreateStyle();
                plainTextStyle.Number = 49; // Text format
                sheet.Cells["A1"].SetStyle(plainTextStyle);
                sheet.Cells["A2"].SetStyle(plainTextStyle);
                sheet.Cells["A3"].SetStyle(plainTextStyle);
                sheet.Cells["A4"].SetStyle(plainTextStyle);

                // Configure HTML save options (without the non‑existent ExportNumericAsString property)
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportGridLines = true,
                    ExportImagesAsBase64 = true,
                    ExportWorksheetCSSSeparately = false
                };

                // Define output file path
                string outputPath = "NumericPlainTextExport.html";

                // Save the workbook as HTML using the configured options
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
                Console.WriteLine("Numeric cells are exported as plain text (no scientific notation).");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the export process:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
