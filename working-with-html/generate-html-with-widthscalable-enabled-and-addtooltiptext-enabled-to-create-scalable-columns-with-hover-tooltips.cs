using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlScalableTooltipDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and populate it with sample data
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Header row
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Price");
                sheet.Cells["C1"].PutValue("Quantity");

                // Sample data rows
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(1.20);
                sheet.Cells["C2"].PutValue(10);

                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(0.80);
                sheet.Cells["C3"].PutValue(15);

                sheet.Cells["A4"].PutValue("Cherry");
                sheet.Cells["B4"].PutValue(2.50);
                sheet.Cells["C4"].PutValue(8);

                // -----------------------------------------------------------------
                // 2. Add a comment to demonstrate tooltip generation
                // -----------------------------------------------------------------
                // The comment text will be exported as a tooltip when the appropriate option is enabled.
                int commentIndex = sheet.Comments.Add(2, 0); // Row 2 (zero‑based), Column 0 (A)
                sheet.Comments[commentIndex].Note = "This is a fruit. Hover to see details.";

                // -----------------------------------------------------------------
                // 3. Configure HTML export options
                // -----------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportActiveWorksheetOnly = true,   // Export only the worksheet we filled
                    ExportGridLines = true,             // Show grid lines in HTML
                    ExportRowColumnHeadings = true      // Export column/row headings (A, B, C…)
                    // Note: ExportCommentsAsTooltips is not available in this version of Aspose.Cells.
                };

                // -----------------------------------------------------------------
                // 4. Save the workbook as HTML using the configured options
                // -----------------------------------------------------------------
                string outputPath = "ScalableColumnsWithTooltips.html";

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save with safety handling
                try
                {
                    workbook.Save(outputPath, htmlOptions);
                    Console.WriteLine($"HTML file successfully generated at: {Path.GetFullPath(outputPath)}");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine("Error while saving the HTML file:");
                    Console.WriteLine(saveEx.Message);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while generating the HTML:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}