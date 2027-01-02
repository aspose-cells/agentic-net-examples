using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Load an existing workbook or create a new one if the file does not exist.
            // -----------------------------------------------------------------
            const string excelFile = "input.xlsx";
            Workbook workbook;

            if (File.Exists(excelFile))
            {
                workbook = new Workbook(excelFile);
            }
            else
            {
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                ws.Cells["A1"].PutValue("Sample Data");
                ws.Cells["B1"].PutValue(123);
                ws.Cells["A2"].PutValue(DateTime.Now);
                workbook.Save(excelFile);
            }

            // -----------------------------------------------------------------
            // 2. Choose the worksheet to render.
            // -----------------------------------------------------------------
            Worksheet sheet = workbook.Worksheets[0];

            // Make the whole sheet fit on a single page.
            sheet.PageSetup.SetFitToPages(1, 1);

            // -----------------------------------------------------------------
            // 3. Configure image options – we need a PNG file.
            // -----------------------------------------------------------------
            ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
            {
                ImageType = Aspose.Cells.Drawing.ImageType.Png,
                OnePagePerSheet = true,          // render each page as a separate image
                HorizontalResolution = 300,      // DPI – improves quality
                VerticalResolution = 300
            };

            // -----------------------------------------------------------------
            // 4. Render the first page of the worksheet to a PNG file.
            // -----------------------------------------------------------------
            const string pngFile = "worksheet_page0.png";

            SheetRender renderer = null;
            try
            {
                renderer = new SheetRender(sheet, imgOptions);
                // Render page index 0 (first page) to the file.
                renderer.ToImage(0, pngFile);
            }
            finally
            {
                // SheetRender does not implement IDisposable, so call Dispose explicitly if created.
                renderer?.Dispose();
            }

            // -----------------------------------------------------------------
            // 5. Generate the HTML <img> tag that references the saved PNG.
            // -----------------------------------------------------------------
            string imgTag = $"<img src=\"{pngFile}\" alt=\"Worksheet Image\" />";
            Console.WriteLine("HTML <img> tag for inclusion in a web page:");
            Console.WriteLine(imgTag);
        }
        catch (Exception ex)
        {
            // Any exception is written to the error stream – no failures are hidden.
            Console.Error.WriteLine($"Error: {ex.Message}");
        }
    }
}