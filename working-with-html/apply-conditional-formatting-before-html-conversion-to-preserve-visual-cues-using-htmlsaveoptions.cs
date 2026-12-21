// Title: Export Excel workbook to HTML with conditional formatting preserved using Aspose.Cells HtmlSaveOptions in C#
// Common Searches: how to export conditional formatting to HTML with Aspose.Cells C# | Aspose.Cells HtmlSaveOptions preserve cell colors when converting to HTML | C# code to apply conditional formatting and save as HTML with grid lines | export Excel to HTML with base64 images and conditional formatting using Aspose.Cells | save only the active worksheet as HTML while keeping conditional formatting in .NET
// Tags: conditional formatting HTML export Aspose.Cells | HtmlSaveOptions ExportGridLines C# | embed images as base64 Aspose.Cells | export active worksheet only HtmlSaveOptions | cell value based style Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using System.Drawing;

namespace ConditionalFormattingHtmlExport
{
    // The example creates a workbook, fills column A with numbers 1‑20, adds a conditional formatting rule that highlights values greater than 10 with a light‑salmon fill, configures HtmlSaveOptions to export grid lines, embed images as Base64, and save only the active worksheet, then saves the workbook as an HTML file preserving the visual cues.
    class Program
    {
        static void Main(string[] args)
        {
            // Output HTML file – adjust as needed for your environment
            string htmlFile = "ConditionalFormattingDemo.html";

            try
            {
                // -------------------------------------------------
                // 1. Create a workbook and populate sample data
                // -------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Fill column A with numbers 1‑20
                for (int i = 0; i < 20; i++)
                {
                    cells[i, 0].PutValue(i + 1);
                }

                // -------------------------------------------------
                // 2. Apply conditional formatting
                //    Highlight values > 10 with a light‑red fill
                // -------------------------------------------------
                // Define the range to which the rule will apply
                CellArea range = CellArea.CreateCellArea("A1", "A20");

                // Add a new conditional formatting collection for the range
                int cfIndex = sheet.ConditionalFormattings.Add();
                FormatConditionCollection collection = sheet.ConditionalFormattings[cfIndex];
                collection.AddArea(range);

                // Create a condition: Cell value greater than 10
                FormatCondition condition = collection[0];
                condition.Type = FormatConditionType.CellValue;
                condition.Operator = OperatorType.GreaterThan;
                condition.Formula1 = "10";

                // Define the style to apply when the condition is true
                Style style = workbook.CreateStyle();
                style.ForegroundColor = Color.LightSalmon;
                style.Pattern = BackgroundType.Solid;
                condition.Style = style;

                // -------------------------------------------------
                // 3. Configure HTML save options
                //    Ensure visual fidelity (grid lines, images as Base64)
                // -------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportGridLines = true,
                    ExportImagesAsBase64 = true,
                    ExportActiveWorksheetOnly = true
                };

                // -------------------------------------------------
                // 4. Save the workbook as HTML
                // -------------------------------------------------
                workbook.Save(htmlFile, htmlOptions);

                Console.WriteLine("Workbook saved to HTML successfully:");
                Console.WriteLine($"  HTML file : {Path.GetFullPath(htmlFile)}");
                Console.WriteLine("Open the HTML file in a browser to verify that cells > 10 are highlighted.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during processing:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
