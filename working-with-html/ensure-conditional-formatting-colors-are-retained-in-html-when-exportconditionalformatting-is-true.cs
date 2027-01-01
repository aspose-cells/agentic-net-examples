// Title: Retaining conditional formatting background colors when exporting a workbook to HTML with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# export workbook to HTML keep conditional formatting colors | How to preserve cell background color from conditional formatting in HTML output using Aspose.Cells | Verify conditional formatting red background in generated HTML with Aspose.Cells .NET | Enable ExportConditionalFormatting in HtmlSaveOptions for Aspose.Cells C# | Check CSS hex color for conditional formatting after saving Excel as HTML with Aspose.Cells
// Tags: Aspose.Cells HTML export with conditional formatting | HtmlSaveOptions ExportConditionalFormatting enabled | C# validate CSS hex for conditional formatting | retain conditional formatting colors in HTML output | apply red background style via conditional formatting Aspose.Cells

using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;

namespace ConditionalFormattingHtmlExport
{
    // The example creates a workbook, adds a conditional formatting rule that colors cells red when their value exceeds 50, saves the workbook to HTML using HtmlSaveOptions (with ExportConditionalFormatting enabled by default), and then reads the generated HTML to confirm that the red background appears as the expected CSS hex color.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate sample data in column A (values 0,10,20,...,90)
                for (int i = 0; i < 10; i++)
                {
                    cells[i, 0].PutValue(i * 10);
                }

                // Add a conditional formatting rule: if cell value > 50, set background to red
                int cfIndex = sheet.ConditionalFormattings.Add();
                FormatConditionCollection cf = sheet.ConditionalFormattings[cfIndex];

                // Define the range A1:A10
                CellArea area = new CellArea
                {
                    StartRow = 0,
                    StartColumn = 0,
                    EndRow = 9,
                    EndColumn = 0
                };
                cf.AddArea(area);

                // Add the condition
                int conditionIndex = cf.AddCondition(
                    FormatConditionType.CellValue,
                    OperatorType.GreaterThan,
                    "50",
                    null);

                // Set the style for the condition (red background)
                FormatCondition condition = cf[conditionIndex];
                Style style = workbook.CreateStyle();
                style.ForegroundColor = Color.Red;
                style.Pattern = BackgroundType.Solid;
                condition.Style = style;

                // Prepare HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportGridLines = true,
                    ExportImagesAsBase64 = true
                    // Conditional formatting is exported by default
                };

                // Define output file path
                string outputHtmlPath = "ConditionalFormattingExport.html";

                // Save the workbook as HTML
                workbook.Save(outputHtmlPath, htmlOptions);
                Console.WriteLine($"Workbook saved to HTML: {outputHtmlPath}");

                // Verify that the HTML contains the expected conditional formatting color
                VerifyConditionalFormattingColor(outputHtmlPath, Color.Red);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="htmlFilePath">Path to the HTML file.</param>
        /// <param name="expectedColor">The color that should appear in the conditional formatting.</param>
        private static void VerifyConditionalFormattingColor(string htmlFilePath, Color expectedColor)
        {
            try
            {
                if (!File.Exists(htmlFilePath))
                {
                    Console.WriteLine($"Verification failed: HTML file '{htmlFilePath}' does not exist.");
                    return;
                }

                string htmlContent = File.ReadAllText(htmlFilePath);

                // Convert the expected color to a CSS hex string (e.g., #ff0000)
                string hexColor = $"#{expectedColor.R:X2}{expectedColor.G:X2}{expectedColor.B:X2}".ToLowerInvariant();

                if (htmlContent.IndexOf(hexColor, StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    Console.WriteLine($"Verification succeeded: Conditional formatting color {hexColor} found in HTML.");
                }
                else
                {
                    Console.WriteLine($"Verification failed: Conditional formatting color {hexColor} NOT found in HTML.");
                    Console.WriteLine("HTML snippet (first 200 characters):");
                    Console.WriteLine(htmlContent.Substring(0, Math.Min(200, htmlContent.Length)));
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("Verification error:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
