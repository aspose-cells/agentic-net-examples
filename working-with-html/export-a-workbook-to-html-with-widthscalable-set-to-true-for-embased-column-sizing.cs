// Title: Export an Excel workbook to HTML with em‑based column widths using Aspose.Cells for .NET
// Common Searches: how to enable em based column sizing when saving Excel as HTML with Aspose.Cells C# | Aspose.Cells HtmlSaveOptions WidthScalable true example | export Excel worksheet to HTML with scalable column widths in .NET | save workbook as HTML with grid lines and base64 images using Aspose.Cells | C# code to export Excel to HTML with responsive column widths
// Tags: HtmlSaveOptions WidthScalable | export workbook to HTML Aspose.Cells | em based column sizing Aspose.Cells | export grid lines HTML Aspose.Cells | export images as base64 HTML Aspose.Cells

using System;
using Aspose.Cells;

namespace ExportWorkbookToHtml
{
    // Creates a workbook, fills sample data, configures HtmlSaveOptions with WidthScalable=true for em‑based column widths, enables grid lines and Base64 image export, and saves the file as WorkbookExport.html.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and add some sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate the worksheet with sample data.
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["C1"].PutValue("Price");

                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["C2"].PutValue(0.5);

                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["C3"].PutValue(0.3);

                sheet.Cells["A4"].PutValue("Cherry");
                sheet.Cells["B4"].PutValue(15);
                sheet.Cells["C4"].PutValue(0.8);

                // -----------------------------------------------------------------
                // 2. Configure HTML save options.
                //    WidthScalable = true enables em‑based column sizing,
                //    which makes column widths scale proportionally with the
                //    surrounding text size.
                // -----------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Enable em‑based column sizing.
                    WidthScalable = true,

                    // Optional: make the output easier to read.
                    ExportGridLines = true,
                    ExportImagesAsBase64 = true,
                    ExportWorksheetCSSSeparately = false
                };

                // -----------------------------------------------------------------
                // 3. Save the workbook as an HTML file using the configured options.
                // -----------------------------------------------------------------
                string outputPath = "WorkbookExport.html";
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"Workbook successfully exported to HTML at: {outputPath}");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing.
                Console.WriteLine("An error occurred while exporting the workbook to HTML:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
