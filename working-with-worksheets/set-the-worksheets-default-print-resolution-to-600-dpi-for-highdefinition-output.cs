using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace SetWorksheetPrintResolution
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and obtain the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "HighDefPrint";

                // Add some sample data so the output is not empty.
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["A2"].PutValue("Apples");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["A3"].PutValue("Bananas");
                sheet.Cells["B3"].PutValue(85);
                sheet.Cells["A4"].PutValue("Cherries");
                sheet.Cells["B4"].PutValue(45);

                // -----------------------------------------------------------------
                // 2. Set the worksheet's default print resolution to 600 DPI.
                //    Use PageSetup.PrintQuality which represents DPI.
                // -----------------------------------------------------------------
                sheet.PageSetup.PrintQuality = 600; // 600 DPI

                // -----------------------------------------------------------------
                // 3. When rendering the sheet to an image, also set the
                //    horizontal and vertical resolution to 600 DPI.
                // -----------------------------------------------------------------
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    HorizontalResolution = 600,
                    VerticalResolution = 600,
                    OnePagePerSheet = true // Render the whole sheet on a single page
                };

                // Render the worksheet to a PNG image.
                string imagePath = Path.Combine(Environment.CurrentDirectory, "HighDefSheet.png");
                SheetRender renderer = new SheetRender(sheet, renderOptions);
                renderer.ToImage(0, imagePath);
                Console.WriteLine($"Worksheet rendered to image at 600 DPI: {imagePath}");

                // -----------------------------------------------------------------
                // 4. Save the workbook as PDF. The PDF will inherit the 600 DPI
                //    setting from PageSetup.PrintQuality.
                // -----------------------------------------------------------------
                string pdfPath = Path.Combine(Environment.CurrentDirectory, "HighDefSheet.pdf");
                workbook.Save(pdfPath, SaveFormat.Pdf);
                Console.WriteLine($"Workbook saved as PDF with 600 DPI print resolution: {pdfPath}");

                // -----------------------------------------------------------------
                // 5. Inform the user that the operation completed successfully.
                // -----------------------------------------------------------------
                Console.WriteLine("Operation completed successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}