// Title: Export an Excel workbook to a single‑file HTML page while excluding workbook and worksheet properties with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export workbook to HTML without document properties | How to hide worksheet tab color when saving Excel as HTML using Aspose.Cells | Save Excel as single HTML file with embedded images and no metadata in C# | C# Aspose.Cells HtmlSaveOptions to disable ExportDocumentProperties and ExportWorksheetProperties | Generate HTML from workbook without custom properties using Aspose.Cells .NET | Export Excel to HTML without workbook properties and separate CSS files Aspose.Cells
// Tags: Aspose.Cells HtmlSaveOptions ExportDocumentProperties false | Aspose.Cells ExportWorksheetProperties false | C# single file HTML export Aspose.Cells | Aspose.Cells embed images as Base64 HTML | Aspose.Cells omit workbook metadata HTML conversion | Aspose.Cells disable worksheet tab color export

using System;
using Aspose.Cells;

namespace ExportWorkbookToHtmlWithoutProperties
{
    // The example creates a workbook, adds built‑in and custom document properties and a worksheet tab color, then configures HtmlSaveOptions with ExportDocumentProperties and ExportWorksheetProperties set to false, embeds images as Base64, and saves the workbook as a single HTML file that contains no workbook or worksheet metadata.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a sample workbook and populate it with some data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Fill some cells with sample data
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Price");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(1.20);
                sheet.Cells["A3"].PutValue("Orange");
                sheet.Cells["B3"].PutValue(0.80);
                sheet.Cells["A4"].PutValue("Total");
                sheet.Cells["B4"].Formula = "=SUM(B2:B3)";

                // Calculate formulas so that the total is evaluated
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 2. Set some workbook and worksheet properties (these will be omitted).
                // -----------------------------------------------------------------
                // Built‑in workbook properties
                workbook.BuiltInDocumentProperties.Author = "John Doe";
                workbook.BuiltInDocumentProperties.Title = "Sample Workbook";

                // Custom workbook property
                workbook.CustomDocumentProperties.Add("Project", "ExportDemo");

                // Worksheet‑level property (e.g., tab color)
                sheet.TabColor = System.Drawing.Color.LightBlue;

                // -----------------------------------------------------------------
                // 3. Configure HtmlSaveOptions to exclude both workbook and worksheet properties.
                // -----------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Do NOT export any document (workbook) properties.
                    ExportDocumentProperties = false,

                    // Do NOT export worksheet properties such as tab color, visibility, etc.
                    ExportWorksheetProperties = false,

                    // Optional: make the HTML output a single file (no separate CSS).
                    ExportWorksheetCSSSeparately = false,

                    // Optional: embed images as Base64 to keep everything in one file.
                    ExportImagesAsBase64 = true
                };

                // -----------------------------------------------------------------
                // 4. Save the workbook as HTML using the configured options.
                // -----------------------------------------------------------------
                string outputPath = "WorkbookWithoutProperties.html";
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"Workbook successfully exported to HTML without properties: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the export process:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
