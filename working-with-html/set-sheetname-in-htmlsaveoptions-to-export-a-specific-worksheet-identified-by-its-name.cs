// Title: Export only a named worksheet to HTML using HtmlSaveOptions in Aspose.Cells for .NET
// Common Searches: How can I export only Sheet2 as an HTML file with Aspose.Cells in C#? | C# code to save a particular worksheet to HTML using Aspose.Cells | Set the active worksheet for HtmlSaveOptions to export a single sheet | Aspose.Cells export selected worksheet to HTML without other sheets | Using HtmlSaveOptions to generate HTML for a named worksheet in .NET
// Tags: Aspose.Cells HtmlSaveOptions ExportActiveWorksheetOnly usage | C# export single worksheet as HTML Aspose.Cells | activate worksheet by index for HTML export | HTML conversion of a specific sheet Aspose.Cells | select worksheet by name before HTML save

using System;
using Aspose.Cells;

// The example creates a workbook with three sheets, configures HtmlSaveOptions to export only the active worksheet, sets the active sheet to the one named "Sheet2" by assigning its index, and saves that sheet as an HTML file.
class Program
{
    static void Main()
    {
        try
        {
            // ------------------------------------------------------------
            // 1. Create a workbook with multiple worksheets.
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();

            // First worksheet (default)
            Worksheet sheet1 = workbook.Worksheets[0];
            sheet1.Name = "Sheet1";
            sheet1.Cells["A1"].PutValue("This is Sheet1");
            sheet1.Cells["A2"].PutValue(100);

            // Second worksheet
            Worksheet sheet2 = workbook.Worksheets.Add("Sheet2");
            sheet2.Cells["A1"].PutValue("This is Sheet2");
            sheet2.Cells["A2"].PutValue(200);

            // Third worksheet (optional, to prove the filter works)
            Worksheet sheet3 = workbook.Worksheets.Add("Sheet3");
            sheet3.Cells["A1"].PutValue("This is Sheet3");
            sheet3.Cells["A2"].PutValue(300);

            // ------------------------------------------------------------
            // 2. Configure HtmlSaveOptions to export only a specific sheet.
            // ------------------------------------------------------------
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                ExportActiveWorksheetOnly = true, // Export only the active sheet
                ExportGridLines = true,
                ExportImagesAsBase64 = true
            };

            // Set the worksheet we want to export as the active sheet
            workbook.Worksheets.ActiveSheetIndex = sheet2.Index;

            // ------------------------------------------------------------
            // 3. Save the workbook to an HTML file using the configured options.
            // ------------------------------------------------------------
            string outputFile = "Sheet2_Export.html";
            workbook.Save(outputFile, htmlOptions);

            Console.WriteLine($"HTML export completed. Only worksheet '{sheet2.Name}' was saved to '{outputFile}'.");
        }
        catch (Exception ex)
        {
            // Report any runtime errors (e.g., missing license, I/O issues)
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.ToString());
        }
    }
}
