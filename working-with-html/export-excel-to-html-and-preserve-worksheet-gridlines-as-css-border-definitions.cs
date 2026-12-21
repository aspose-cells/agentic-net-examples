// Title: How to export an Excel workbook to HTML with worksheet gridlines preserved as CSS borders in C# using Aspose.Cells
// Common Searches: C# Aspose.Cells export worksheet to HTML with gridlines as CSS borders | Save Excel file as HTML while keeping gridlines visible using Aspose.Cells .NET | Aspose.Cells HtmlSaveOptions ExportGridLines example in C# | Generate HTML from Excel with CSS borders for gridlines using Aspose.Cells | Preserve Excel worksheet gridlines when converting to HTML with Aspose.Cells
// Tags: Aspose.Cells ExportGridLines option | HTML export of Excel preserving gridlines | CSS border generation for Excel gridlines | Single CSS file output Aspose.Cells HtmlSaveOptions | C# convert Excel to HTML with visible gridlines

using System;
using Aspose.Cells;

namespace ExportExcelToHtmlWithGridlines
{
    // The sample creates a workbook, fills it with data, ensures gridlines are visible, and configures HtmlSaveOptions (ExportGridLines = true, ExportWorksheetCSSSeparately = false, ExportActiveWorksheetOnly = true) to export the active worksheet to a single HTML file where the Excel gridlines are rendered as CSS borders.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a sample workbook (or load an existing one)
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "SampleData";

                // Populate some data so the gridlines are visible
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["C1"].PutValue("Price");

                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["C2"].PutValue(0.75);

                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(85);
                sheet.Cells["C3"].PutValue(0.55);

                sheet.Cells["A4"].PutValue("Cherry");
                sheet.Cells["B4"].PutValue(60);
                sheet.Cells["C4"].PutValue(1.20);

                // Ensure the worksheet gridlines are visible (default is true)
                sheet.IsGridlinesVisible = true;

                // -----------------------------------------------------------------
                // 2. Configure HTML save options to export gridlines as CSS borders
                // -----------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Export the gridlines – they will be rendered as CSS border definitions
                    ExportGridLines = true,

                    // Keep all CSS in a single file (makes the HTML self‑contained)
                    ExportWorksheetCSSSeparately = false,

                    // Export only the active worksheet (simplifies the output)
                    ExportActiveWorksheetOnly = true
                };

                // -----------------------------------------------------------------
                // 3. Save the workbook as HTML
                // -----------------------------------------------------------------
                string outputHtmlPath = "ExportedWithGridlines.html";
                workbook.Save(outputHtmlPath, htmlOptions);

                Console.WriteLine("Workbook successfully exported to HTML with gridlines preserved:");
                Console.WriteLine($"   {outputHtmlPath}");
            }
            catch (Exception ex)
            {
                // Any exception will be printed to the console – no failures are hidden
                Console.WriteLine("An error occurred during the export process:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
