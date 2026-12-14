// Title: How to export an Aspose.Cells workbook to HTML while excluding document properties using C#
// Common Searches: C# Aspose.Cells export workbook to HTML without document properties | Aspose.Cells HtmlSaveOptions ExportDocumentProperties false example in C# | Generate HTML from Excel file using Aspose.Cells and hide built‑in properties | Save Excel workbook as HTML with Aspose.Cells while omitting metadata | Aspose.Cells C# export to HTML exclude author and title properties
// Tags: Aspose.Cells HtmlSaveOptions ExportDocumentProperties false | C# Aspose.Cells export workbook to HTML | HTML export without Excel document properties | Aspose.Cells hide built‑in properties in HTML output | Excel to HTML conversion excluding metadata using Aspose.Cells

using System;
using Aspose.Cells;

namespace ExportWorkbookToHtmlWithoutProperties
{
    // The example creates a Workbook, fills cells with sample data, sets built‑in document properties, configures HtmlSaveOptions with ExportDocumentProperties set to false (and optional grid line and UTF‑8 encoding), and saves the workbook as an HTML file. The resulting HTML output does not contain any of the workbook's document properties.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the output HTML file
                string outputHtmlPath = "WorkbookWithoutProperties.html";

                // Create a new workbook and access the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some sample data
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Price");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(1.25);
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(0.80);
                sheet.Cells["A4"].PutValue("Total");
                sheet.Cells["B4"].Formula = "=SUM(B2:B3)";

                // Set some built‑in document properties (these will be omitted in the HTML)
                workbook.BuiltInDocumentProperties.Author = "John Doe";
                workbook.BuiltInDocumentProperties.Title = "Sample Product List";
                workbook.BuiltInDocumentProperties.Company = "Acme Corp";

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Do NOT export document properties to the generated HTML
                    ExportDocumentProperties = false,

                    // Optional: you can control other aspects, e.g., whether to export grid lines
                    ExportGridLines = true,

                    // Optional: set the output encoding if needed
                    Encoding = System.Text.Encoding.UTF8
                };

                // Save the workbook as HTML using the configured options
                workbook.Save(outputHtmlPath, htmlOptions);

                Console.WriteLine($"Workbook successfully exported to HTML without document properties:");
                Console.WriteLine($"  Output file: {outputHtmlPath}");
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
