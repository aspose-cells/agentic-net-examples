using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace AsposeCellsImageToHtml
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the PNG image will be saved.
            // Adjust the path as needed for your environment.
            string outputImagePath = "WorksheetPage1.png";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a workbook and populate it with sample data.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["A4"].PutValue("Total");
                sheet.Cells["B4"].Formula = "SUM(B2:B3)";

                // Calculate any formulas that were added.
                workbook.CalculateFormula();

                // ------------------------------------------------------------
                // 2. Configure page setup so the sheet fits on a single page.
                // ------------------------------------------------------------
                sheet.PageSetup.SetFitToPages(1, 1);
                sheet.PageSetup.PrintArea = "A1:B4";

                // ------------------------------------------------------------
                // 3. Set up image rendering options (PNG, one page per sheet).
                // ------------------------------------------------------------
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Png,
                    OnePagePerSheet = true
                };

                // ------------------------------------------------------------
                // 4. Render the worksheet to a PNG file.
                // ------------------------------------------------------------
                SheetRender renderer = new SheetRender(sheet, options);

                if (renderer.PageCount == 0)
                {
                    Console.WriteLine("No pages were generated for the worksheet. Exiting.");
                    return;
                }

                // Render the first (and only) page.
                renderer.ToImage(0, outputImagePath);
                Console.WriteLine($"Worksheet successfully rendered to \"{outputImagePath}\".");

                // ------------------------------------------------------------
                // 5. Generate the HTML <img> tag that references the saved PNG.
                // ------------------------------------------------------------
                string imgTag = $"<img src=\"{outputImagePath}\" alt=\"Worksheet Image\" />";
                Console.WriteLine("HTML <img> tag for inclusion in web pages:");
                Console.WriteLine(imgTag);
            }
            catch (Exception ex)
            {
                // Report any errors without swallowing them.
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}