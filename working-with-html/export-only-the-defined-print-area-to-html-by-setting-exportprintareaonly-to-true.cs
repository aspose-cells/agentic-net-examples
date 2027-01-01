// Title: Export only the defined print area of a worksheet to HTML with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# export worksheet print area to HTML | Save only the print area as HTML using HtmlSaveOptions in .NET | C# Aspose.Cells ExportPrintAreaOnly true example | Generate HTML from Excel with limited print range Aspose.Cells | How to set print area before exporting to HTML with Aspose.Cells
// Tags: Aspose.Cells HtmlSaveOptions ExportPrintAreaOnly | C# set worksheet print area | Aspose.Cells HTML export grid lines | Export active worksheet only Aspose.Cells | Aspose.Cells print area HTML conversion

using System;
using System.IO;
using Aspose.Cells;

namespace ExportPrintAreaToHtml
{
    // The example creates a workbook, defines a print area (A1:C4), configures HtmlSaveOptions to export only that print area (with optional grid lines and without headings), and saves the active worksheet as an HTML file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output HTML file
            const string outputHtmlPath = "PrintAreaExport.html";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DataSheet";

                // Fill some sample data
                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["C1"].PutValue("Price");

                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["C2"].PutValue(0.5);

                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["C3"].PutValue(0.3);

                sheet.Cells["A4"].PutValue("Cherry");
                sheet.Cells["B4"].PutValue(15);
                sheet.Cells["C4"].PutValue(1.2);

                // Define a print area (e.g., only the first three columns and rows 1‑4)
                sheet.PageSetup.PrintArea = "A1:C4";

                // Configure HTML save options to export only the defined print area
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportPrintAreaOnly = true,          // Export only the print area
                    ExportGridLines = true,              // Show grid lines (optional)
                    ExportHeadings = false,              // Omit row/column headings (optional)
                    ExportActiveWorksheetOnly = true     // Export only the active worksheet (optional)
                };

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputHtmlPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook to HTML using the configured options
                workbook.Save(outputHtmlPath, htmlOptions);

                Console.WriteLine($"HTML file successfully created at: {outputHtmlPath}");
                Console.WriteLine("Only the defined print area was exported.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while exporting to HTML:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
