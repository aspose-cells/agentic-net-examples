// Title: How to export an Aspose.Cells workbook to HTML with a custom TableCssId using HtmlSaveOptions in C#
// Common Searches: Aspose.Cells C# export workbook to HTML with custom table CSS id | Set TableCssId in HtmlSaveOptions when saving Excel as HTML using Aspose.Cells | Embed images as Base64 in HTML output from Aspose.Cells | Disable gridlines in HTML export with Aspose.Cells C# | Save Excel workbook as a single‑file HTML using Aspose.Cells HtmlSaveOptions
// Tags: Aspose.Cells HtmlSaveOptions TableCssId | export workbook to HTML Aspose.Cells C# | embed images base64 Aspose.Cells HTML | disable gridlines Aspose.Cells HTML export | inline CSS Aspose.Cells HTML output

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlExportDemo
{
    // The example creates a new Workbook, populates a worksheet with sample data and total formulas, calculates the formulas, configures HtmlSaveOptions (custom TableCssId, Base64‑encoded images, inline CSS, and gridlines disabled), and saves the workbook as an HTML file. It logs the output path and the applied TableCssId, handles exceptions, and disposes the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the generated HTML file
            string outputHtmlPath = "ExportedWorkbook.html";

            Workbook workbook = null;
            try
            {
                // Create a new workbook
                workbook = new Workbook();

                // Access the default worksheet
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "SampleData";

                // Fill sample data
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

                // Add total row with formulas
                sheet.Cells["A5"].PutValue("Total");
                sheet.Cells["B5"].Formula = "SUM(B2:B4)";
                sheet.Cells["C5"].Formula = "SUM(C2:C4)";

                // Calculate formulas
                workbook.CalculateFormula();

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    TableCssId = "MyCustomTable",          // Custom CSS id for the table
                    ExportImagesAsBase64 = true,           // Embed images as Base64
                    ExportWorksheetCSSSeparately = false,  // Keep CSS in the same file
                    ExportGridLines = false                // Optional compact output
                };

                // Save the workbook as HTML using the configured options
                workbook.Save(outputHtmlPath, htmlOptions);

                Console.WriteLine($"Workbook successfully exported to HTML at: {outputHtmlPath}");
                Console.WriteLine($"Table CSS Id set to: {htmlOptions.TableCssId}");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing
                Console.Error.WriteLine("An error occurred while exporting the workbook to HTML:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Ensure resources are released
                workbook?.Dispose();
            }
        }
    }
}
