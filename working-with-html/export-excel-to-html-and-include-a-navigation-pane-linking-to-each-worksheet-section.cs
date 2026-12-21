// Title: Generate a single self‑contained HTML file with a worksheet navigation pane from an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export all worksheets to one HTML file with navigation links | How to create a self‑contained HTML report from Excel using Aspose.Cells and embed images as Base64 | Aspose.Cells HtmlSaveOptions settings to include worksheet navigation pane in HTML output | Programmatically create a sample Excel workbook in C# before converting to HTML with Aspose.Cells | Export Excel grid lines to HTML using Aspose.Cells
// Tags: export workbook to HTML with navigation pane Aspose.Cells | HtmlSaveOptions ExportActiveWorksheetOnly false | embed images as base64 in HTML Aspose.Cells | create sample Excel workbook programmatically C# | preserve grid lines in HTML export Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ExcelToHtmlWithNavigation
{
    // The program checks for a file named sample.xlsx, creates a three‑sheet workbook (Sales, Inventory, Summary) if it does not exist, loads the workbook, configures HtmlSaveOptions to export all worksheets into a single self‑contained HTML file with embedded Base64 images, visible grid lines, and an automatic navigation pane linking each worksheet, then saves the output as sample.html.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputFile = "sample.xlsx";
            string outputFile = "sample.html";

            try
            {
                // Ensure the input workbook exists; if not, create a sample workbook
                if (!File.Exists(inputFile))
                {
                    CreateSampleWorkbook(inputFile);
                    Console.WriteLine($"Sample workbook created at '{Path.GetFullPath(inputFile)}'.");
                }

                // Load the workbook (File.Exists already checked)
                Workbook workbook = new Workbook(inputFile);
                Console.WriteLine($"Workbook '{inputFile}' loaded successfully. Worksheets count: {workbook.Worksheets.Count}");

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Export all worksheets into a single HTML file
                    ExportActiveWorksheetOnly = false,

                    // Export images as Base64 to make the HTML self‑contained
                    ExportImagesAsBase64 = true,

                    // Keep grid lines visible for better readability
                    ExportGridLines = true
                };

                // Save the workbook as HTML with the navigation pane (enabled by default when multiple worksheets are exported)
                workbook.Save(outputFile, htmlOptions);
                Console.WriteLine($"Workbook successfully exported to HTML at '{Path.GetFullPath(outputFile)}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during the export process:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="filePath">The file path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string filePath)
        {
            try
            {
                // Create a new workbook (contains one default worksheet)
                Workbook wb = new Workbook();

                // Worksheet 1 – Sales
                Worksheet ws1 = wb.Worksheets[0];
                ws1.Name = "Sales";
                ws1.Cells["A1"].PutValue("Product");
                ws1.Cells["B1"].PutValue("Quantity");
                ws1.Cells["A2"].PutValue("Apple");
                ws1.Cells["B2"].PutValue(120);
                ws1.Cells["A3"].PutValue("Banana");
                ws1.Cells["B3"].PutValue(85);

                // Worksheet 2 – Inventory
                Worksheet ws2 = wb.Worksheets.Add("Inventory");
                ws2.Cells["A1"].PutValue("Item");
                ws2.Cells["B1"].PutValue("Stock");
                ws2.Cells["A2"].PutValue("Laptop");
                ws2.Cells["B2"].PutValue(45);
                ws2.Cells["A3"].PutValue("Monitor");
                ws2.Cells["B3"].PutValue(78);

                // Worksheet 3 – Summary
                Worksheet ws3 = wb.Worksheets.Add("Summary");
                ws3.Cells["A1"].PutValue("Report generated on:");
                ws3.Cells["B1"].PutValue(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));

                // Save the workbook to the specified path
                wb.Save(filePath, SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("Failed to create sample workbook:");
                Console.Error.WriteLine(ex.Message);
                throw;
            }
        }
    }
}
