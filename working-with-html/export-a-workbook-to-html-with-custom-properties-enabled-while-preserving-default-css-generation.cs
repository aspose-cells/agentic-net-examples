// Title: Export an Excel workbook to HTML with embedded CSS and custom document properties using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export workbook to HTML with custom document properties and embedded CSS | How to preserve default CSS while saving Excel as HTML using Aspose.Cells | Save Excel file as HTML with gridlines and custom properties in .NET | C# Aspose.Cells HtmlSaveOptions ExportWorksheetCSSSeparately false example | Export Excel to HTML with embedded stylesheet and custom properties using Aspose.Cells
// Tags: Aspose.Cells HtmlSaveOptions ExportWorksheetCSSSeparately | HTML export with embedded CSS Aspose.Cells | custom document properties Excel to HTML Aspose.Cells | preserve gridlines Excel HTML conversion C# | C# Aspose.Cells HTML conversion options

using System;
using System.IO;
using Aspose.Cells;

namespace ExportWorkbookToHtml
{
    // The example loads or creates an Excel workbook, adds custom document properties, configures HtmlSaveOptions to embed CSS and keep gridlines, and then saves the workbook as an HTML file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the input Excel file (replace with your actual file if needed)
                string inputPath = "SampleWorkbook.xlsx";

                // Load the workbook. If the file does not exist, create a new workbook with sample data.
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "DemoSheet";

                    // Add some sample data
                    ws.Cells["A1"].PutValue("Product");
                    ws.Cells["B1"].PutValue("Price");
                    ws.Cells["A2"].PutValue("Apple");
                    ws.Cells["B2"].PutValue(1.25);
                    ws.Cells["A3"].PutValue("Banana");
                    ws.Cells["B3"].PutValue(0.80);

                    // Add custom document properties to demonstrate export of custom properties
                    workbook.CustomDocumentProperties.Add("ExportedBy", "Aspose.Cells Demo");
                    workbook.CustomDocumentProperties.Add("ExportDate", DateTime.Now);

                    Console.WriteLine("Created a new workbook with sample data and custom properties.");
                }

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Preserve default CSS generation (embed CSS in the HTML file)
                    ExportWorksheetCSSSeparately = false,

                    // Keep gridlines visible (default is true)
                    ExportGridLines = true
                };

                // Output HTML file path
                string outputHtml = "WorkbookExport.html";

                // Perform the export
                workbook.Save(outputHtml, htmlOptions);
                Console.WriteLine($"Workbook successfully exported to HTML file \"{outputHtml}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the export process:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
