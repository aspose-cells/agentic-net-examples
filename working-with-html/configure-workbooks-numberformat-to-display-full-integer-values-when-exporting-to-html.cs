// Title: Export workbook to HTML with integer-only number format using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export large integers to HTML without scientific notation | set custom number format "0" for a range before saving as HTML in .NET | apply StyleFlag.NumberFormat to worksheet cells in Aspose.Cells | how to prevent scientific notation in HTML output from Aspose.Cells | save Excel workbook as HTML with integer formatting using Aspose.Cells
// Tags: integer number format Aspose.Cells | HTML export custom number format C# | StyleFlag NumberFormat Aspose.Cells | apply style to MaxDisplayRange Aspose.Cells | avoid scientific notation in HTML Aspose.Cells

using System;
using Aspose.Cells;

namespace NumberFormatHtmlExportDemo
{
    // The example creates a workbook, fills cells with large integer values, defines a style with the custom format "0" to force integer display, applies the style to the used range using a StyleFlag that targets NumberFormat, configures HtmlSaveOptions, and saves the workbook as an HTML file that shows full integer values without scientific notation.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate integer values
                sheet.Cells["A1"].PutValue(123456789);
                sheet.Cells["A2"].PutValue(987654321);
                sheet.Cells["A3"].PutValue(12345);
                sheet.Cells["A4"].PutValue(0);
                sheet.Cells["A5"].PutValue(-2147483648); // Min Int32

                // Create a style that forces integer display without scientific notation
                Style intStyle = workbook.CreateStyle();
                intStyle.Custom = "0"; // Integer format

                // Apply only the number format part of the style
                StyleFlag flag = new StyleFlag();
                flag.NumberFormat = true;

                // Apply the style to the used range
                Aspose.Cells.Range usedRange = sheet.Cells.MaxDisplayRange;
                usedRange.ApplyStyle(intStyle, flag);

                // Prepare HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportImagesAsBase64 = true // Optional: embed images as Base64
                };

                // Define output file path
                string outputHtml = "IntegerValuesExport.html";

                // Save the workbook as HTML
                workbook.Save(outputHtml, htmlOptions);

                Console.WriteLine($"Workbook successfully saved to HTML: {outputHtml}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
