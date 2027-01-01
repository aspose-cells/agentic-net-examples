using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a simple workbook with some data (required for printing)
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Cells["A1"].PutValue("Hello");
            sheet.Cells["A2"].PutValue("World");

            // -----------------------------------------------------------------
            // 2. Create ImageOrPrintOptions (no direct access to PrinterSettings)
            // -----------------------------------------------------------------
            ImageOrPrintOptions printOptions = new ImageOrPrintOptions
            {
                // The default image format is PNG; no need to set ImageFormat explicitly.
                // Additional options can be set here if required.
            };

            // -----------------------------------------------------------------
            // 3. Render the first page to an image
            //    This demonstrates that the options are usable without explicit
            //    printer settings.
            // -----------------------------------------------------------------
            SheetRender renderer = new SheetRender(workbook.Worksheets[0], printOptions);
            string outputPath = "output_page0.png";

            // Render and save the image
            renderer.ToImage(0, outputPath);
            Console.WriteLine($"Rendering completed. Image saved to {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}