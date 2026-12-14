// Title: Export an Excel workbook to HTML without workbook properties using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export Excel to HTML without workbook metadata | How to disable ExportWorkbookProperties in HtmlSaveOptions | Convert .xlsx file to .html while omitting document properties using Aspose.Cells | C# example saving workbook as HTML without built‑in properties | Aspose.Cells HtmlSaveOptions settings to hide workbook properties
// Tags: Aspose.Cells HtmlSaveOptions configuration | HTML export without workbook properties | C# Excel to HTML conversion Aspose.Cells | disable workbook properties in HTML output | export .xlsx to .html without document properties

using System;
using Aspose.Cells;

namespace ExportWorkbookToHtml
{
    // The sample loads an existing Excel file or creates a new workbook, sets HtmlSaveOptions.ExportWorkbookProperties to false, and saves the workbook as an HTML file, ensuring that workbook properties and metadata are omitted from the generated HTML.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input Excel file (you can change this to any existing file)
            string inputPath = "SampleWorkbook.xlsx";

            // Path to the output HTML file
            string outputPath = "WorkbookWithoutProperties.html";

            try
            {
                // Load the workbook (if the file does not exist, create a new one)
                Workbook workbook;
                if (System.IO.File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    // Create a new workbook with some sample data
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "DemoSheet";

                    sheet.Cells["A1"].PutValue("Product");
                    sheet.Cells["B1"].PutValue("Price");
                    sheet.Cells["A2"].PutValue("Apple");
                    sheet.Cells["B2"].PutValue(1.25);
                    sheet.Cells["A3"].PutValue("Banana");
                    sheet.Cells["B3"].PutValue(0.80);

                    // Add a couple of built‑in document properties to demonstrate that they will be omitted
                    workbook.BuiltInDocumentProperties.Title = "Demo Workbook";
                    workbook.BuiltInDocumentProperties.Author = "Aspose Example";

                    Console.WriteLine("Created a new workbook with sample data and document properties.");
                }

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Disable exporting of workbook properties
                    ExportWorkbookProperties = false,

                    // (Optional) You can also control other aspects, e.g., whether to export worksheet properties
                    // ExportWorksheetProperties = false,

                    // Keep the default export of grid lines and other visual settings
                    ExportGridLines = true
                };

                // Save the workbook as HTML using the configured options
                workbook.Save(outputPath, htmlOptions);
                Console.WriteLine($"Workbook successfully exported to HTML without workbook properties: \"{outputPath}\"");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
