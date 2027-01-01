// Title: Export a single‑sheet workbook to HTML with external CSS files using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export workbook to HTML with separate CSS files | How to generate a CSS folder when saving Excel as HTML using Aspose.Cells | Save Excel worksheet as HTML without base64 images Aspose.Cells .NET | HtmlSaveOptions ExportWorksheetCSSSeparately example C# | Create external CSS for each worksheet when converting Excel to HTML Aspose.Cells
// Tags: HtmlSaveOptions ExportWorksheetCSSSeparately | Aspose.Cells HTML export external CSS files | C# workbook to HTML without embedded images | create CSS subfolder for HTML output Aspose.Cells | single worksheet HTML conversion Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ExportWorkbookToHtml
{
    // The example creates an output directory, builds a one‑sheet workbook with sample data, configures HtmlSaveOptions to export each worksheet’s CSS to a separate file and to disable base64 image embedding, saves the workbook as HTML, and places the generated CSS files in a dedicated "css" subfolder, then logs the file locations.
    class Program
    {
        static void Main(string[] args)
        {
            // Define the output directory (current working directory)
            string outputDir = Path.Combine(Directory.GetCurrentDirectory(), "ExportResult");
            Directory.CreateDirectory(outputDir);

            // Path for the generated HTML file
            string htmlPath = Path.Combine(outputDir, "SingleSheetExport.html");

            // Folder for CSS files (Aspose.Cells will create it if it does not exist)
            string cssFolderName = "css";
            string cssFolderPath = Path.Combine(outputDir, cssFolderName);
            Directory.CreateDirectory(cssFolderPath);

            try
            {
                // ------------------------------------------------------------
                // 1. Create a workbook with a single worksheet and some data
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "SampleData";

                // Populate a few cells with sample data
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Price");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(1.20);
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(0.80);
                sheet.Cells["A4"].PutValue("Cherry");
                sheet.Cells["B4"].PutValue(2.50);

                // ------------------------------------------------------------
                // 2. Configure HTML save options
                // ------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    // Export each worksheet's CSS into a separate file
                    ExportWorksheetCSSSeparately = true,

                    // Keep the HTML file tidy by not embedding images as base64
                    ExportImagesAsBase64 = false
                };

                // ------------------------------------------------------------
                // 3. Save the workbook as HTML
                // ------------------------------------------------------------
                workbook.Save(htmlPath, htmlOptions);

                // ------------------------------------------------------------
                // 4. Inform the user about the results
                // ------------------------------------------------------------
                Console.WriteLine("Workbook successfully exported to HTML.");
                Console.WriteLine($"HTML file: {htmlPath}");
                Console.WriteLine($"CSS files are located in: {cssFolderPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the export process:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
