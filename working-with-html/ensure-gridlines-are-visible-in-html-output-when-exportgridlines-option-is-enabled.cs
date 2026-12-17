// Title: How to export an Excel workbook to HTML with visible gridlines using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export worksheet to HTML with gridlines enabled | Enable ExportGridLines in HtmlSaveOptions when saving Excel as HTML | Save only the active sheet as HTML with visible borders using Aspose.Cells | C# code example for exporting Excel to HTML with gridlines via Aspose.Cells | Aspose.Cells HtmlSaveOptions ExportGridLines true usage
// Tags: Aspose.Cells HtmlSaveOptions ExportGridLines | C# export Excel to HTML with gridlines | Export active worksheet only Aspose.Cells | HTML generation with visible Excel gridlines | Aspose.Cells HTML gridline support

using System;
using Aspose.Cells;

namespace AsposeCellsGridlinesHtmlExport
{
    // The example creates a workbook, fills cells A1:B4 with sample data, configures HtmlSaveOptions to set ExportGridLines = true and ExportActiveWorksheetOnly = true, and saves the file as 'WorkbookWithGridLines.html', producing HTML that displays the worksheet's gridlines.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and populate it with sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Add header row
                worksheet.Cells["A1"].PutValue("Product");
                worksheet.Cells["B1"].PutValue("Price");

                // Add some data rows
                worksheet.Cells["A2"].PutValue("Apple");
                worksheet.Cells["B2"].PutValue(1.25);

                worksheet.Cells["A3"].PutValue("Banana");
                worksheet.Cells["B3"].PutValue(0.80);

                worksheet.Cells["A4"].PutValue("Cherry");
                worksheet.Cells["B4"].PutValue(2.10);

                // -----------------------------------------------------------------
                // 2. Configure HTML save options to export gridlines.
                // -----------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Enable gridlines in the generated HTML.
                    ExportGridLines = true,

                    // Export only the active worksheet (the one we just edited).
                    ExportActiveWorksheetOnly = true
                };

                // -----------------------------------------------------------------
                // 3. Save the workbook as an HTML file using the configured options.
                // -----------------------------------------------------------------
                string outputPath = "WorkbookWithGridLines.html";
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"HTML file saved successfully to \"{outputPath}\".");
                Console.WriteLine("The generated HTML includes visible gridlines because ExportGridLines was set to true.");
            }
            catch (Exception ex)
            {
                // Any exception will be printed to the console.
                Console.WriteLine("An error occurred while exporting the workbook to HTML:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
