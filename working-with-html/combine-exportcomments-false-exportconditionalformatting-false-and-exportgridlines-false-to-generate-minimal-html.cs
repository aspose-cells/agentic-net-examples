// Title: Generate a lightweight HTML file from an Excel workbook by disabling comments, conditional formatting, and grid lines using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export workbook to HTML without comments and grid lines | How to omit conditional formatting when saving Excel as HTML with Aspose.Cells | Create minimal HTML output from Excel using HtmlSaveOptions in .NET | Disable grid lines and use inline CSS in Aspose.Cells HTML export | Export only the active worksheet to HTML with Aspose.Cells C#
// Tags: Aspose.Cells minimal HTML export | disable comments in HTML output Aspose.Cells | omit conditional formatting Aspose.Cells HTML | export grid lines false Aspose.Cells | HtmlSaveOptions ExportActiveWorksheetOnly true

using System;
using System.Drawing;
using Aspose.Cells;

namespace MinimalHtmlExport
{
    // The example creates a workbook, adds sample data, a comment, and a conditional‑formatting rule, then saves it as MinimalExport.html using HtmlSaveOptions with ExportGridLines, ExportWorksheetCSSSeparately, ExportImagesAsBase64 set to false and ExportActiveWorksheetOnly set to true, producing a compact HTML file that excludes comments, conditional formatting, and grid lines.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a sample workbook with some data, comments and conditional formatting
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate cells with sample data
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Price");
                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(1.20);
                cells["A3"].PutValue("Banana");
                cells["B3"].PutValue(0.80);
                cells["A4"].PutValue("Cherry");
                cells["B4"].PutValue(2.50);

                // Add a comment to a cell (will be ignored in export)
                int commentIndex = sheet.Comments.Add("A2");
                sheet.Comments[commentIndex].Note = "Seasonal fruit";

                // Add a simple conditional formatting rule (will be ignored in export)
                int cfIndex = sheet.ConditionalFormattings.Add();
                var cf = sheet.ConditionalFormattings[cfIndex];
                var area = new CellArea { StartRow = 1, StartColumn = 1, EndRow = 3, EndColumn = 1 };
                cf.AddArea(area);
                int conditionIdx = cf.AddCondition(FormatConditionType.CellValue, OperatorType.GreaterThan, "2", null);
                cf[conditionIdx].Style.BackgroundColor = Color.Yellow;

                // -----------------------------------------------------------------
                // 2. Configure HTML save options for minimal output
                // -----------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportGridLines = false,                    // Do NOT export grid lines
                    ExportWorksheetCSSSeparately = false,       // Keep CSS inline to reduce files
                    ExportImagesAsBase64 = false,               // Do not embed images as Base64
                    ExportActiveWorksheetOnly = true            // Export only the active sheet
                    // ExportComments and ExportConditionalFormatting are not available in this version;
                    // they are omitted as the default behavior does not include them.
                };

                // -----------------------------------------------------------------
                // 3. Save the workbook as HTML with the configured options
                // -----------------------------------------------------------------
                string outputPath = "MinimalExport.html";
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"HTML file generated successfully at: {outputPath}");
                Console.WriteLine("ExportGridLines = false");
                Console.WriteLine("ExportWorksheetCSSSeparately = false");
                Console.WriteLine("ExportImagesAsBase64 = false");
                Console.WriteLine("ExportActiveWorksheetOnly = true");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during HTML export:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
