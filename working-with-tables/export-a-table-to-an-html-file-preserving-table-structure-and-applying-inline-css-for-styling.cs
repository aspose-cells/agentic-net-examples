// Title: Export an Excel worksheet to a single HTML file with inline CSS and embedded images using Aspose.Cells for .NET (C#)
// Common Searches: c# aspnet export excel worksheet to html with inline styles using Aspose.Cells | how to save workbook as a single html file with embedded images Aspose.Cells | asp.net generate html table from excel preserving grid lines Aspose.Cells | Aspose.Cells HtmlSaveOptions export grid lines and base64 images in C# | create html report from excel data with inline CSS using Aspose.Cells
// Tags: Aspose.Cells HtmlSaveOptions inline CSS | C# export worksheet to HTML single file | embed images as Base64 Aspose.Cells | preserve grid lines in HTML export | auto-fit columns for HTML output Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

namespace ExportTableToHtml
{
    // The example creates a workbook, fills a range with product data, applies bold header styling, auto‑fits columns, and saves the worksheet as a single HTML file (ProductInventory.html). HtmlSaveOptions are configured to keep CSS inline, export grid lines, and embed images as Base64, ensuring the HTML retains the original table layout and styling.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate the worksheet with sample tabular data
                // Header row
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Category");
                sheet.Cells["C1"].PutValue("Price");
                sheet.Cells["D1"].PutValue("Quantity");

                // Data rows
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue("Fruit");
                sheet.Cells["C2"].PutValue(0.5);
                sheet.Cells["D2"].PutValue(120);

                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue("Fruit");
                sheet.Cells["C3"].PutValue(0.3);
                sheet.Cells["D3"].PutValue(200);

                sheet.Cells["A4"].PutValue("Carrot");
                sheet.Cells["B4"].PutValue("Vegetable");
                sheet.Cells["C4"].PutValue(0.2);
                sheet.Cells["D4"].PutValue(150);

                sheet.Cells["A5"].PutValue("Detergent");
                sheet.Cells["B5"].PutValue("Cleaning");
                sheet.Cells["C5"].PutValue(3.99);
                sheet.Cells["D5"].PutValue(30);

                // 3. Apply simple styling to the header row (bold + background)
                Style headerStyle = workbook.CreateStyle();
                headerStyle.Font.IsBold = true;
                headerStyle.ForegroundColor = Color.LightGray;
                headerStyle.Pattern = BackgroundType.Solid;
                StyleFlag flag = new StyleFlag { All = true };
                sheet.Cells.CreateRange("A1:D1").ApplyStyle(headerStyle, flag);

                // 4. Auto‑fit columns so the HTML looks tidy
                sheet.AutoFitColumns();

                // 5. Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Keep CSS inline (no external stylesheet)
                    ExportWorksheetCSSSeparately = false,

                    // Export grid lines so the table borders are visible
                    ExportGridLines = true,

                    // Encode images as Base64 to keep a single HTML file
                    ExportImagesAsBase64 = true
                };

                // 6. Define output path
                string outputPath = "ProductInventory.html";

                // 7. Save the workbook as HTML using the configured options
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"HTML file successfully created at: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during HTML export:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
