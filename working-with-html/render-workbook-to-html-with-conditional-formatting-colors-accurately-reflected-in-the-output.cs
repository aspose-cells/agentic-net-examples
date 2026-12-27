using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsHtmlExport
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output HTML file
            string outputHtmlPath = Path.Combine(Environment.CurrentDirectory, "ConditionalFormattingDemo.html");

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and populate it with sample data
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Fill header
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Sales");

                // Sample data
                string[] products = { "Widget", "Gadget", "Doohickey", "Thingamajig", "Contraption" };
                double[] sales = { 75, 45, 20, 90, 15 };

                for (int i = 0; i < products.Length; i++)
                {
                    cells[i + 2, 0].PutValue(products[i]); // Column A
                    cells[i + 2, 1].PutValue(sales[i]);   // Column B
                }

                // ------------------------------------------------------------
                // 2. Apply conditional formatting to the Sales column
                //    - Sales >= 80  => Red background
                //    - Sales <= 30  => Green background
                // ------------------------------------------------------------
                int firstRow = 1;                     // Row 2 (zero‑based)
                int lastRow = products.Length;        // Row 6 (zero‑based index of last data row)
                int firstColumn = 1;                  // Column B
                int lastColumn = 1;                   // Column B

                // Add a ConditionalFormatting object covering the range B2:B6
                int cfIndex = sheet.ConditionalFormattings.Add();
                var cf = sheet.ConditionalFormattings[cfIndex]; // ConditionalFormatting instance

                // Define the cell area (CellArea has no parameterized constructor)
                var area = new CellArea
                {
                    StartRow = firstRow,
                    StartColumn = firstColumn,
                    EndRow = lastRow,
                    EndColumn = lastColumn
                };
                cf.AddArea(area);

                // Rule 1: Sales >= 80 (red fill)
                int redConditionIndex = cf.AddCondition(
                    FormatConditionType.CellValue,
                    OperatorType.GreaterOrEqual,
                    "80",
                    null);
                var conditionRed = cf[redConditionIndex];
                Style styleRed = workbook.CreateStyle();
                styleRed.ForegroundColor = ColorTranslator.FromHtml("#FFCCCC"); // light red
                styleRed.Pattern = BackgroundType.Solid;
                conditionRed.Style = styleRed;

                // Rule 2: Sales <= 30 (green fill)
                int greenConditionIndex = cf.AddCondition(
                    FormatConditionType.CellValue,
                    OperatorType.LessOrEqual,
                    "30",
                    null);
                var conditionGreen = cf[greenConditionIndex];
                Style styleGreen = workbook.CreateStyle();
                styleGreen.ForegroundColor = ColorTranslator.FromHtml("#CCFFCC"); // light green
                styleGreen.Pattern = BackgroundType.Solid;
                conditionGreen.Style = styleGreen;

                // ------------------------------------------------------------
                // 3. Configure HTML save options
                // ------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportGridLines = true,          // Keep gridlines visible
                    ExportImagesAsBase64 = true      // Embed images as Base64
                    // ExportConditionalFormatting is enabled by default
                };

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputHtmlPath) ?? Environment.CurrentDirectory;
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // ------------------------------------------------------------
                // 4. Save the workbook as HTML
                // ------------------------------------------------------------
                try
                {
                    workbook.Save(outputHtmlPath, htmlOptions);
                    Console.WriteLine($"Workbook successfully saved to HTML at: {outputHtmlPath}");
                    Console.WriteLine("Open the file in a browser to verify that conditional formatting colors are displayed correctly.");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine("Error while saving the workbook to HTML:");
                    Console.WriteLine(saveEx.Message);
                }
            }
            catch (Exception ex)
            {
                // Runtime safety: report any errors
                Console.WriteLine("An error occurred during the HTML export process:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}