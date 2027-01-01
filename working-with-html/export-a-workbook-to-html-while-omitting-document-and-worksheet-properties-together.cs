// Title: Export an Excel workbook to HTML without document or worksheet properties using Aspose.Cells for .NET
// Common Searches: Aspose.Cells export Excel to HTML without document properties C# | How to hide worksheet properties when saving a workbook as HTML in .NET | C# HtmlSaveOptions to omit custom document and worksheet metadata in HTML output
// Tags: Aspose.Cells HtmlSaveOptions ExportDocumentProperties false | Aspose.Cells HtmlSaveOptions ExportWorksheetProperties false | export workbook to HTML without metadata .NET | disable worksheet tab color export Aspose.Cells | C# Excel to HTML conversion omit properties

using System;
using Aspose.Cells;

namespace ExportWorkbookToHtml
{
    // The example loads an Excel file (or creates a sample workbook), configures HtmlSaveOptions with ExportDocumentProperties and ExportWorksheetProperties set to false, and saves the workbook as an HTML file, ensuring that both document‑level and worksheet‑level metadata such as custom properties and tab colors are excluded from the generated HTML.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the source Excel file. Change as needed.
                string sourcePath = "Sample.xlsx";

                // Load the workbook. If the file does not exist, create a simple workbook.
                Workbook workbook;
                if (System.IO.File.Exists(sourcePath))
                {
                    workbook = new Workbook(sourcePath);
                }
                else
                {
                    Console.WriteLine($"Source file \"{sourcePath}\" not found. Creating a sample workbook.");
                    workbook = CreateSampleWorkbook();
                }

                // Configure HTML save options to omit both document and worksheet properties.
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportDocumentProperties = false,   // Do not export built‑in/custom document properties.
                    ExportWorksheetProperties = false   // Do not export worksheet‑level properties (e.g., tab color, visibility).
                };

                // Destination HTML file.
                string outputPath = "ExportedWorkbook.html";

                // Save the workbook as HTML with the configured options.
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"Workbook successfully exported to HTML without document and worksheet properties.");
                Console.WriteLine($"Output file: {System.IO.Path.GetFullPath(outputPath)}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the export process:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <returns>A populated Workbook instance.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate some sample data.
            ws.Cells["A1"].PutValue("Product");
            ws.Cells["B1"].PutValue("Price");
            ws.Cells["A2"].PutValue("Apple");
            ws.Cells["B2"].PutValue(1.20);
            ws.Cells["A3"].PutValue("Banana");
            ws.Cells["B3"].PutValue(0.80);
            ws.Cells["A4"].PutValue("Total");
            ws.Cells["B4"].Formula = "=SUM(B2:B3)";

            // Calculate formulas so that the total is evaluated.
            wb.CalculateFormula();

            // Add a custom document property to demonstrate that it will be omitted.
            wb.CustomDocumentProperties.Add("DemoProperty", "Should not appear in HTML");

            // Add a worksheet property (e.g., tab color) to demonstrate omission.
            ws.TabColor = System.Drawing.Color.LightBlue;

            return wb;
        }
    }
}
