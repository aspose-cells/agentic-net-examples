using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace ResizeWorksheetImage
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Determine the source workbook file.
                // If a path is supplied as the first argument, use it; otherwise create a sample workbook.
                string sourcePath = args.Length > 0 ? args[0] : null;
                Workbook workbook;

                if (!string.IsNullOrEmpty(sourcePath) && File.Exists(sourcePath))
                {
                    Console.WriteLine($"Loading workbook from \"{sourcePath}\"...");
                    workbook = new Workbook(sourcePath);
                }
                else
                {
                    Console.WriteLine("No valid workbook path supplied. Creating a sample workbook in memory.");
                    workbook = CreateSampleWorkbook();
                }

                // Choose the first worksheet (or any you need)
                Worksheet sheet = workbook.Worksheets[0];

                // Configure image rendering options
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Png,
                    // Ensure the whole sheet fits on one page; otherwise multiple pages may be generated.
                    OnePagePerSheet = true
                };

                // Set the desired output size to 800x600 pixels.
                // The third parameter (keepAspectRatio) is set to false to force exact dimensions.
                imgOptions.SetDesiredSize(800, 600, false);

                // Render the worksheet to an image using SheetRender.
                SheetRender renderer = new SheetRender(sheet, imgOptions);

                // The workbook may contain more than one page; we render the first page.
                // If you need all pages, iterate from 0 to renderer.PageCount - 1.
                string outputFile = "Worksheet_800x600.png";
                renderer.ToImage(0, outputFile);

                Console.WriteLine($"Worksheet rendered and saved to \"{outputFile}\" with size 800x600 pixels.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Creates a simple workbook with sample data for demonstration purposes.
        /// </summary>
        /// <returns>A Workbook instance populated with sample data.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate some sample data
            ws.Cells["A1"].PutValue("Item");
            ws.Cells["B1"].PutValue("Quantity");
            ws.Cells["C1"].PutValue("Price");

            ws.Cells["A2"].PutValue("Apple");
            ws.Cells["B2"].PutValue(10);
            ws.Cells["C2"].PutValue(0.5);

            ws.Cells["A3"].PutValue("Banana");
            ws.Cells["B3"].PutValue(5);
            ws.Cells["C3"].PutValue(0.3);

            ws.Cells["A4"].PutValue("Orange");
            ws.Cells["B4"].PutValue(8);
            ws.Cells["C4"].PutValue(0.4);

            // Add a simple total formula
            ws.Cells["B5"].PutValue("Total:");
            ws.Cells["C5"].Formula = "=SUM(C2:C4)";

            // Adjust column widths for better appearance
            ws.AutoFitColumns();

            return wb;
        }
    }
}