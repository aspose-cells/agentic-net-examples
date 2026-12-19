// Title: Generate HTML from an Excel workbook in C# while preserving conditional‑formatting background colors using Aspose.Cells
// Common Searches: C# Aspose.Cells export worksheet to HTML with conditional formatting colors retained | How to keep cell background colors from conditional formatting when saving Excel as HTML using Aspose.Cells | Aspose.Cells HtmlSaveOptions ExportWorksheetCSSSeparately example for preserving conditional formatting | Export Excel to self‑contained HTML with inline CSS and conditional formatting in .NET | Retain conditional formatting colors in HTML output with Aspose.Cells .NET
// Tags: Aspose.Cells HtmlSaveOptions ExportWorksheetCSSSeparately | preserve conditional formatting colors in HTML export | C# self-contained HTML from Excel with inline CSS | embed images as Base64 Aspose.Cells | background color retention for conditional formatting

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsHtmlExport
{
    // The sample creates a workbook, adds sales data, applies two conditional‑formatting rules that set LightGreen or LightSalmon backgrounds based on values, configures HtmlSaveOptions to embed CSS inline and images as Base64, and saves the sheet as an HTML file where the conditional‑formatting background colors are retained.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Populate some sample data
                // -----------------------------------------------------------------
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Sales");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(80);
                sheet.Cells["A4"].PutValue("Cherry");
                sheet.Cells["B4"].PutValue(150);
                sheet.Cells["A5"].PutValue("Date");
                sheet.Cells["B5"].PutValue(60);

                // -----------------------------------------------------------------
                // 3. Add conditional formatting that changes the background color
                //    based on the sales value.
                // -----------------------------------------------------------------
                // Create a new conditional formatting rule collection
                int cfIndex = sheet.ConditionalFormattings.Add();
                // This returns a collection of format conditions for the added rule
                FormatConditionCollection cfCollection = sheet.ConditionalFormattings[cfIndex];

                // Define the range to which the rule applies (B2:B5)
                CellArea area = new CellArea
                {
                    StartRow = 1,   // B2 (zero‑based)
                    StartColumn = 1,
                    EndRow = 4,     // B5
                    EndColumn = 1
                };
                cfCollection.AddArea(area);

                // Add a condition: if cell value > 100, set background to LightGreen
                int conditionIndex = cfCollection.AddCondition(
                    FormatConditionType.CellValue,
                    OperatorType.GreaterThan,
                    "100",
                    null);
                FormatCondition condition = cfCollection[conditionIndex];
                Style style = workbook.CreateStyle();
                style.ForegroundColor = System.Drawing.Color.LightGreen;
                style.Pattern = BackgroundType.Solid;
                condition.Style = style;

                // Add another condition: if cell value <= 100, set background to LightSalmon
                int conditionIndex2 = cfCollection.AddCondition(
                    FormatConditionType.CellValue,
                    OperatorType.LessOrEqual,
                    "100",
                    null);
                FormatCondition condition2 = cfCollection[conditionIndex2];
                Style style2 = workbook.CreateStyle();
                style2.ForegroundColor = System.Drawing.Color.LightSalmon;
                style2.Pattern = BackgroundType.Solid;
                condition2.Style = style2;

                // -----------------------------------------------------------------
                // 4. Configure HTML save options
                // -----------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html);
                // Export CSS inline to guarantee that background colors are not lost
                // due to external stylesheet handling.
                htmlOptions.ExportWorksheetCSSSeparately = false;
                // Optional: embed images as Base64 to keep the HTML self‑contained.
                htmlOptions.ExportImagesAsBase64 = true;
                // Optional: make any generated images transparent (does not affect colors).
                htmlOptions.ImageOptions.Transparent = true;

                // -----------------------------------------------------------------
                // 5. Save the workbook as HTML
                // -----------------------------------------------------------------
                string outputPath = "ConditionalFormatting.html";

                // Ensure the directory for the output file exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"HTML file successfully saved to '{outputPath}'.");
                Console.WriteLine("Open the file in a browser to verify that cell background colors");
                Console.WriteLine("reflect the conditional formatting rules.");
            }
            catch (Exception ex)
            {
                // Any exception will be printed to the console – do not hide failures.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
