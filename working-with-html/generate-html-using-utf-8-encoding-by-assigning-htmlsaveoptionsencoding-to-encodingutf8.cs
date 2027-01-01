// Title: Save an Aspose.Cells workbook as UTF-8 encoded HTML using HtmlSaveOptions in C#
// Common Searches: C# how to export Excel workbook to HTML with UTF-8 charset using Aspose.Cells | setting HtmlSaveOptions.Encoding to UTF8 for Aspose.Cells HTML export in .NET | Aspose.Cells save workbook as HTML with UTF-8 encoding example code | configure HTML output encoding when converting Excel to HTML with Aspose.Cells C# | Aspose.Cells HtmlSaveOptions UTF-8 HTML export tutorial
// Tags: Aspose.Cells HtmlSaveOptions UTF-8 encoding | C# Excel to HTML conversion Aspose.Cells | configure HTML charset Aspose.Cells | HTML export options for Excel workbook C# | save workbook as HTML with base64 images Aspose

using System;
using System.Text;
using Aspose.Cells;

namespace AsposeCellsHtmlExport
{
    // The sample creates a Workbook, fills it with sample data, configures HtmlSaveOptions to use UTF-8 encoding (enabling grid lines, base64 images, and inline CSS), and saves the workbook as an HTML file named "ExportedWorkbook.html".
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some sample data
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Price");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(1.25);
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(0.80);
                sheet.Cells["A4"].PutValue("Cherry");
                sheet.Cells["B4"].PutValue(2.50);

                // Configure HTML save options with UTF-8 encoding
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Ensure the output HTML file is encoded in UTF-8
                    Encoding = Encoding.UTF8,

                    // Optional: make the HTML more readable
                    ExportGridLines = true,
                    ExportImagesAsBase64 = true,
                    ExportWorksheetCSSSeparately = false
                };

                // Define output file name
                string outputPath = "ExportedWorkbook.html";

                // Save the workbook as HTML using the configured options
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"Workbook successfully saved as HTML with UTF-8 encoding to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while exporting the workbook to HTML:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
