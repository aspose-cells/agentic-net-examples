// Title: Export a specific print area to compact HTML without worksheet metadata using Aspose.Cells for C#
// Common Searches: C# Aspose.Cells export only the defined print area to HTML | How to hide worksheet name and properties when saving Excel as HTML with Aspose.Cells | Aspose.Cells HtmlSaveOptions generate minimal HTML from a cell range | Save Excel range A1:C5 as HTML without gridlines using Aspose.Cells C# | Export workbook to HTML with ExportPrintAreaOnly and without sheet tabs in C#
// Tags: HtmlSaveOptions ExportPrintAreaOnly C# | Aspose.Cells omit worksheet properties HTML export | export Excel range to HTML Aspose.Cells | compact HTML output from Excel Aspose.Cells | define print area before HTML conversion C#

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ExportWorkbookToHtml
{
    // The example creates a workbook, fills it with sample data, sets the print area to A1:C5, configures HtmlSaveOptions to export only that area while disabling worksheet properties, gridlines, and headings, and saves the result as a compact HTML file using Aspose.Cells for C#.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output HTML file
            string outputHtmlPath = "WorkbookWithPrintArea.html";

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "SampleData";

            // Populate some sample data
            sheet.Cells["A1"].PutValue("Product");
            sheet.Cells["B1"].PutValue("Quantity");
            sheet.Cells["C1"].PutValue("Price");

            sheet.Cells["A2"].PutValue("Apple");
            sheet.Cells["B2"].PutValue(120);
            sheet.Cells["C2"].PutValue(0.5);

            sheet.Cells["A3"].PutValue("Banana");
            sheet.Cells["B3"].PutValue(80);
            sheet.Cells["C3"].PutValue(0.3);

            sheet.Cells["A4"].PutValue("Cherry");
            sheet.Cells["B4"].PutValue(150);
            sheet.Cells["C4"].PutValue(0.8);

            sheet.Cells["A5"].PutValue("Date");
            sheet.Cells["B5"].PutValue(60);
            sheet.Cells["C5"].PutValue(1.2);

            // Define the print area (A1:C5)
            sheet.PageSetup.PrintArea = "A1:C5";

            // Configure HTML save options
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                // Export only the defined print area
                ExportPrintAreaOnly = true,

                // Omit worksheet properties such as sheet name, tab color etc.
                // This property exists in Aspose.Cells 23.9+; if using an older version,
                // the property may be unavailable and can be omitted safely.
                ExportWorksheetProperties = false,

                // Optional: make the HTML more compact
                ExportGridLines = false,
                ExportHeadings = false
            };

            try
            {
                // Save the workbook as HTML using the configured options
                workbook.Save(outputHtmlPath, htmlOptions);
                Console.WriteLine($"Workbook successfully exported to HTML at: {outputHtmlPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while exporting to HTML:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
