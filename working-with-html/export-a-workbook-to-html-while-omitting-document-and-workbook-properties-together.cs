// Title: How to save an Excel workbook as HTML while excluding both document and workbook properties with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export Excel to HTML without document properties | Save workbook as HTML and hide built‑in metadata using HtmlSaveOptions | C# Aspose.Cells ExportDocumentProperties false example | How to omit workbook custom properties when converting Excel to HTML in .NET | Generate clean HTML from Excel without metadata using Aspose.Cells
// Tags: HtmlSaveOptions exclude document metadata | ExportWorkbookProperties false Aspose.Cells | C# generate HTML from Excel without properties | Aspose.Cells HTML conversion without workbook metadata | Aspose.Cells clean HTML export

using System;
using Aspose.Cells;

namespace ExportWorkbookToHtml
{
    // The sample loads or creates a workbook, configures HtmlSaveOptions with ExportDocumentProperties and ExportWorkbookProperties set to false, and saves the workbook as an HTML file, producing output that contains no built‑in document or custom workbook metadata.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the input Excel file (replace with an existing file or create a new one)
                string inputPath = "Sample.xlsx";

                // Load the workbook; if the file does not exist we create a simple workbook instead
                Workbook workbook;
                if (System.IO.File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    // Create a new workbook with some sample data
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "Demo";

                    sheet.Cells["A1"].PutValue("Product");
                    sheet.Cells["B1"].PutValue("Price");
                    sheet.Cells["A2"].PutValue("Apple");
                    sheet.Cells["B2"].PutValue(1.25);
                    sheet.Cells["A3"].PutValue("Banana");
                    sheet.Cells["B3"].PutValue(0.80);

                    // Set some document properties to demonstrate that they will be omitted
                    workbook.BuiltInDocumentProperties.Author = "John Doe";
                    workbook.BuiltInDocumentProperties.Title = "Sample Workbook";
                }

                // Configure HTML save options to omit both document and workbook properties
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Do not export built‑in document properties (author, title, etc.)
                    ExportDocumentProperties = false,

                    // Do not export workbook‑level properties (custom properties, etc.)
                    ExportWorkbookProperties = false,

                    // Optional: make the HTML output cleaner
                    ExportGridLines = true,
                    ExportImagesAsBase64 = true
                };

                // Output HTML file path
                string outputPath = "WorkbookWithoutProperties.html";

                // Save the workbook as HTML using the configured options
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"Workbook successfully exported to HTML without document and workbook properties.");
                Console.WriteLine($"Output file: {System.IO.Path.GetFullPath(outputPath)}");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors; do not hide failures
                Console.Error.WriteLine("An error occurred during the export process:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
