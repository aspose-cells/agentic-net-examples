// Title: How to export worksheet names as <h1> headings in a single HTML file using Aspose.Cells HtmlSaveOptions (C#)
// Common Searches: C# Aspose.Cells export multiple worksheets to one HTML file with sheet titles as headings | Aspose.Cells HtmlSaveOptions ExportHeadings true example for .NET | Save Excel workbook as HTML with worksheet names displayed as headings in C# | Include grid lines and UTF-8 encoding when converting Excel to HTML with Aspose.Cells | Export all worksheets to HTML without losing sheet names using Aspose.Cells
// Tags: Aspose.Cells HtmlSaveOptions ExportHeadings property | convert Excel to HTML with worksheet headings C# | include grid lines in HTML export Aspose.Cells | set UTF-8 encoding for HTML output Aspose.Cells | export workbook to single HTML file Aspose.Cells

using System;
using Aspose.Cells;

namespace ExportWorksheetHeadingsToHtml
{
    // The example creates a workbook with three worksheets (SalesData, EmployeeInfo, Summary), populates them with data, configures HtmlSaveOptions (ExportHeadings=true, ExportActiveWorksheetOnly=false, ExportGridLines=true, UTF-8 encoding), and saves the workbook as a single HTML file where each worksheet name appears as an <h1> heading.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook with multiple worksheets and sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();

                // First worksheet (default name is "Sheet1")
                Worksheet sheet1 = workbook.Worksheets[0];
                sheet1.Name = "SalesData";
                sheet1.Cells["A1"].PutValue("Product");
                sheet1.Cells["B1"].PutValue("Quantity");
                sheet1.Cells["A2"].PutValue("Apple");
                sheet1.Cells["B2"].PutValue(120);
                sheet1.Cells["A3"].PutValue("Banana");
                sheet1.Cells["B3"].PutValue(85);

                // Second worksheet
                Worksheet sheet2 = workbook.Worksheets.Add("EmployeeInfo");
                sheet2.Cells["A1"].PutValue("Employee");
                sheet2.Cells["B1"].PutValue("Department");
                sheet2.Cells["A2"].PutValue("John Doe");
                sheet2.Cells["B2"].PutValue("Finance");
                sheet2.Cells["A3"].PutValue("Jane Smith");
                sheet2.Cells["B3"].PutValue("HR");

                // Third worksheet
                Worksheet sheet3 = workbook.Worksheets.Add("Summary");
                sheet3.Cells["A1"].PutValue("Report Generated On");
                sheet3.Cells["B1"].PutValue(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));

                // -----------------------------------------------------------------
                // 2. Configure HtmlSaveOptions to export worksheet names as headings.
                // -----------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // When true, each worksheet name will appear as a heading (h1) in the HTML.
                    ExportHeadings = true, // Obsolete but still functional; retains original behavior.

                    // Export all worksheets (default is false, which exports only the active sheet).
                    ExportActiveWorksheetOnly = false,

                    // Optional: make the HTML more readable by exporting grid lines.
                    ExportGridLines = true,

                    // Optional: set the encoding to UTF-8 explicitly.
                    Encoding = System.Text.Encoding.UTF8
                };

                // -----------------------------------------------------------------
                // 3. Save the workbook to an HTML file using the configured options.
                // -----------------------------------------------------------------
                string outputPath = "WorkbookWithHeadings.html";
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"HTML file successfully saved to '{outputPath}'.");
                Console.WriteLine("Open the file in a web browser to verify that each worksheet name appears as a heading.");
            }
            catch (Exception ex)
            {
                // -----------------------------------------------------------------
                // 4. Report any errors that occur during processing.
                // -----------------------------------------------------------------
                Console.Error.WriteLine("An error occurred while exporting the workbook to HTML:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
