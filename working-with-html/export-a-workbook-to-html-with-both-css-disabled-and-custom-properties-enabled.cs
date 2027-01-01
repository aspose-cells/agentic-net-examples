// Title: Export an Aspose.Cells workbook to a single‑file HTML page with CSS disabled and custom document properties included (C#)
// Common Searches: c# aspocells export workbook to html without external css file | how to include custom document properties when saving a workbook as html using aspocells | aspocells htmlsaveoptions embed images as base64 and disable css generation | save aspocells workbook as self‑contained html in c# | aspocells export worksheet css separately false example
// Tags: Aspose.Cells HTML export disabling separate CSS | Embedding images as Base64 in Aspose.Cells HTML output | Exporting custom document properties with Aspose.Cells HTMLSaveOptions | HtmlSaveOptions ExportWorksheetCSSSeparately setting | Generating single‑file self‑contained HTML from workbook in C# | C# Aspose.Cells HTMLSaveOptions usage example

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlExport
{
    // The example creates a workbook, adds sample data and custom document properties, configures HtmlSaveOptions to disable separate CSS files and embed images as Base64, then saves the workbook as a single self‑contained HTML file with the custom properties included.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the output HTML file
                string outputHtmlPath = "ExportedWorkbook.html";

                // Ensure the directory for the output file exists
                string outputDir = Path.GetDirectoryName(outputHtmlPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some sample data
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Price");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(1.20);
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(0.80);
                sheet.Cells["A4"].PutValue("Cherry");
                sheet.Cells["B4"].PutValue(2.50);

                // Add a few custom document properties (these will be exported when supported)
                workbook.CustomDocumentProperties.Add("Project", "DemoExport");
                workbook.CustomDocumentProperties.Add("ExportedBy", Environment.UserName);
                workbook.CustomDocumentProperties.Add("ExportDate", DateTime.Now);

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Disable separate CSS file generation
                    ExportWorksheetCSSSeparately = false,
                    // Embed images as Base64 to keep HTML self‑contained
                    ExportImagesAsBase64 = true
                };

                // Save the workbook as HTML using the configured options
                workbook.Save(outputHtmlPath, htmlOptions);

                Console.WriteLine($"Workbook successfully exported to HTML at: {outputHtmlPath}");
                Console.WriteLine("CSS generation was disabled and custom properties were included where supported.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
