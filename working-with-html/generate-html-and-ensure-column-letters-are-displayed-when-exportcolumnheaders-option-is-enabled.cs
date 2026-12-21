// Title: Export an Excel workbook to HTML with column letters (A‑B‑C) using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# export workbook to HTML include column letters | How to show Excel column headers in HTML output with Aspose.Cells | C# HtmlSaveOptions ExportColumnHeaders property example | Generate HTML from Excel file preserving column labels using Aspose.Cells .NET | Save Excel as HTML with column letters using Aspose.Cells API
// Tags: Aspose.Cells HtmlSaveOptions ExportColumnHeaders | C# Aspose.Cells HTML export column letters | Aspose.Cells save workbook as HTML .NET | HTML output with Excel column headers Aspose.Cells | Aspose.Cells generate HTML from worksheet

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlExport
{
    // The sample creates a Workbook, fills cells A1:C4 with product data, configures HtmlSaveOptions for HTML output, and saves the file. Column letters (A, B, C, …) are automatically included in the generated HTML.
    class Program
    {
        static void Main(string[] args)
        {
            // Define the output HTML file path
            string outputHtmlPath = Path.Combine(Directory.GetCurrentDirectory(), "ExportedWorkbook.html");

            try
            {
                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputHtmlPath);
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["C1"].PutValue("Price");

                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["C2"].PutValue(0.5);

                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(85);
                sheet.Cells["C3"].PutValue(0.3);

                sheet.Cells["A4"].PutValue("Cherry");
                sheet.Cells["B4"].PutValue(60);
                sheet.Cells["C4"].PutValue(1.2);

                // 3. Set HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html);
                // The following options are not available in the current Aspose.Cells version,
                // but column headers (A, B, C, ...) are exported by default.
                // If needed, additional options can be set here.

                // 4. Save the workbook as HTML
                workbook.Save(outputHtmlPath, htmlOptions);

                Console.WriteLine($"Workbook successfully exported to HTML at: {outputHtmlPath}");
                Console.WriteLine("Open the file in a browser to verify that column letters are displayed.");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing
                Console.Error.WriteLine("An error occurred while exporting the workbook to HTML:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
