// Title: Generate HTML from an Excel workbook with row numbers using Aspose.Cells HtmlSaveOptions in C#
// Common Searches: C# Aspose.Cells export workbook to HTML with row numbers displayed | How to enable row and column headings when saving Excel as HTML with Aspose.Cells | Aspose.Cells HtmlSaveOptions example for preserving Excel layout in HTML | Save Excel file as HTML while keeping row headers using Aspose.Cells .NET | Enable PresentationPreference and row headings in HTML output with Aspose.Cells
// Tags: Aspose.Cells HtmlSaveOptions ExportRowColumnHeadings | C# Excel to HTML with column headings | HTML export preserving Excel layout Aspose.Cells | Aspose.Cells PresentationPreference HTML output | Save workbook as HTML with headings C#

using System;
using Aspose.Cells;

namespace AsposeCellsHtmlExportDemo
{
    // The sample creates a workbook, fills it with data, configures HtmlSaveOptions with ExportRowColumnHeadings set to true and PresentationPreference enabled, then saves the workbook as an HTML file that shows both row numbers and column letters.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and add sample data
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Header row
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Name");
                sheet.Cells["C1"].PutValue("Score");

                // Data rows
                sheet.Cells["A2"].PutValue(1);
                sheet.Cells["B2"].PutValue("Alice");
                sheet.Cells["C2"].PutValue(85);

                sheet.Cells["A3"].PutValue(2);
                sheet.Cells["B3"].PutValue("Bob");
                sheet.Cells["C3"].PutValue(92);

                sheet.Cells["A4"].PutValue(3);
                sheet.Cells["B4"].PutValue("Charlie");
                sheet.Cells["C4"].PutValue(78);

                // 2. Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    // Export both row numbers and column letters
                    ExportRowColumnHeadings = true,
                    // Enable nicer presentation if desired
                    PresentationPreference = true
                };

                // 3. Define output file path
                string outputPath = "ExportedWithRowHeaders.html";

                // 4. Save the workbook as HTML using the configured options
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"HTML file successfully saved to '{outputPath}'.");
                Console.WriteLine("Row numbers and column letters are displayed because ExportRowColumnHeadings was set to true.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during HTML export:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
