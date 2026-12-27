using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsImageCrop
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input Excel file (must exist in the same folder as the executable or provide full path)
            string excelPath = args.Length > 0 ? args[0] : "input.xlsx";
            // Output PNG file after rendering (and cropping via print area)
            string outputPngPath = "cropped_page.png";

            try
            {
                // Verify the Excel file exists
                if (!File.Exists(excelPath))
                {
                    Console.Error.WriteLine($"Error: Excel file \"{excelPath}\" not found.");
                    return;
                }

                // Load workbook
                Workbook workbook = new Workbook(excelPath);
                Worksheet sheet = workbook.Worksheets[0]; // Use the first worksheet

                // ------------------------------------------------------------
                // OPTIONAL: Define a print area that corresponds to the desired crop.
                // This example crops the worksheet to the range B2:E20.
                // Adjust the range as needed for your specific rectangle.
                // ------------------------------------------------------------
                sheet.PageSetup.PrintArea = "B2:E20";

                // Set up rendering options for PNG output
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    OnePagePerSheet = true, // Render the whole (cropped) sheet onto a single page
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                // Render the first page to a PNG file
                SheetRender sheetRender = new SheetRender(sheet, renderOptions);
                if (sheetRender.PageCount == 0)
                {
                    Console.Error.WriteLine("Error: No pages were generated for the worksheet.");
                    return;
                }

                // Save the rendered (cropped) image
                sheetRender.ToImage(0, outputPngPath);
                Console.WriteLine($"Worksheet rendered and cropped to PNG: {outputPngPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}