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
            // 1. Load an existing workbook or create a new one with sample data.
            // -----------------------------------------------------------------
            const string inputPath = "input.xlsx";
            Workbook workbook;

            if (System.IO.File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                ws.Name = "SampleSheet";
                ws.Cells["A1"].PutValue("High‑DPI Print Test");
                ws.Cells["A2"].PutValue(DateTime.Now);
                ws.Cells["B1"].PutValue("Value");
                ws.Cells["B2"].PutValue(12345);
                Console.WriteLine("Created a new workbook with sample data.");
            }

            // ---------------------------------------------------------------
            // 2. Configure print (render) resolution to 300 DPI.
            //    The HorizontalResolution and VerticalResolution properties of
            //    ImageOrPrintOptions control the DPI for image rendering.
            // ---------------------------------------------------------------
            ImageOrPrintOptions printOptions = new ImageOrPrintOptions
            {
                // Set both axes to 300 DPI for high‑quality output.
                HorizontalResolution = 300,
                VerticalResolution   = 300,

                // Render to PNG (lossless) so the DPI setting is preserved.
                ImageType = Aspose.Cells.Drawing.ImageType.Png
            };

            // ---------------------------------------------------------------
            // 3. Render each worksheet to image files using the 300‑DPI options.
            // ---------------------------------------------------------------
            for (int sheetIndex = 0; sheetIndex < workbook.Worksheets.Count; sheetIndex++)
            {
                Worksheet sheet = workbook.Worksheets[sheetIndex];
                SheetRender renderer = new SheetRender(sheet, printOptions);

                for (int page = 0; page < renderer.PageCount; page++)
                {
                    string outFile = $"Sheet{sheetIndex + 1}_Page{page + 1}_300dpi.png";
                    renderer.ToImage(page, outFile);
                    Console.WriteLine($"Saved \"{outFile}\" (300 DPI).");
                }
            }

            // ---------------------------------------------------------------
            // 4. (Optional) Save the workbook itself to verify that the source
            //    file remains unchanged apart from any modifications you may have
            //    performed.
            // ---------------------------------------------------------------
            const string outputPath = "output.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved as \"{outputPath}\".");

        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}