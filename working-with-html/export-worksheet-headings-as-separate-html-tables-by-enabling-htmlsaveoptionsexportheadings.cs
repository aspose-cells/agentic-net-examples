// Title: Export Excel row and column headings as separate HTML tables using Aspose.Cells HtmlSaveOptions in C#
// Common Searches: Aspose.Cells C# export worksheet headings as separate HTML tables | How to enable ExportHeadings in HtmlSaveOptions for .NET | Save Excel workbook to HTML with grid lines and headings using Aspose.Cells | Export Excel column and row headers to HTML tables with Aspose.Cells | C# Aspose.Cells HTML conversion with Base64 embedded images
// Tags: HtmlSaveOptions ExportHeadings C# | export Excel headings to HTML Aspose.Cells | Aspose.Cells HTML conversion with grid lines | embed images as Base64 in Aspose.Cells HTML output | multiple worksheets HTML export Aspose.Cells | separate HTML tables for row and column headers

using System;
using System.IO;
using Aspose.Cells;

namespace ExportHeadingsExample
{
    // The example creates a workbook with two worksheets, fills them with data, configures HtmlSaveOptions to set ExportHeadings, ExportGridLines, and ExportImagesAsBase64, and saves the workbook as an HTML file where each worksheet's row and column headings are emitted as separate HTML tables placed before the worksheet content.
    class Program
    {
        static void Main(string[] args)
        {
            // Define the output HTML file path
            string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "ExportHeadings.html");

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and populate it with sample data
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();

                // Worksheet 1
                Worksheet sheet1 = workbook.Worksheets[0];
                sheet1.Name = "SalesData";
                sheet1.Cells["A1"].PutValue("Product");
                sheet1.Cells["B1"].PutValue("Quantity");
                sheet1.Cells["C1"].PutValue("Price");
                sheet1.Cells["A2"].PutValue("Apple");
                sheet1.Cells["B2"].PutValue(120);
                sheet1.Cells["C2"].PutValue(0.5);
                sheet1.Cells["A3"].PutValue("Banana");
                sheet1.Cells["B3"].PutValue(85);
                sheet1.Cells["C3"].PutValue(0.3);

                // Worksheet 2
                Worksheet sheet2 = workbook.Worksheets.Add("EmployeeInfo");
                sheet2.Cells["A1"].PutValue("ID");
                sheet2.Cells["B1"].PutValue("Name");
                sheet2.Cells["C1"].PutValue("Department");
                sheet2.Cells["A2"].PutValue(101);
                sheet2.Cells["B2"].PutValue("John Doe");
                sheet2.Cells["C2"].PutValue("Finance");
                sheet2.Cells["A3"].PutValue(102);
                sheet2.Cells["B3"].PutValue("Jane Smith");
                sheet2.Cells["C3"].PutValue("HR");

                // ------------------------------------------------------------
                // 2. Configure HTML save options to export headings as separate tables
                // ------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    // When true, row and column headings (the Excel grid headers) are
                    // exported as separate HTML tables placed before the worksheet content.
                    ExportHeadings = true,

                    // Optional: keep the default style for a cleaner output
                    ExportGridLines = true,

                    // Optional: embed images as Base64 to keep a single HTML file
                    ExportImagesAsBase64 = true
                };

                // ------------------------------------------------------------
                // 3. Save the workbook to HTML using the configured options
                // ------------------------------------------------------------
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"Workbook successfully saved to HTML with headings exported.");
                Console.WriteLine($"Output file: {outputPath}");
            }
            catch (Exception ex)
            {
                // Any exception (e.g., missing license, file I/O issues) will be reported here
                Console.Error.WriteLine("An error occurred while exporting the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
