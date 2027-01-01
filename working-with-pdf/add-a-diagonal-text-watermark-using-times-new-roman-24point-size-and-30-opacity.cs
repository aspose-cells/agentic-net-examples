using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Rendering;

class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and add some sample content.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Demo";
            sheet.Cells["A1"].PutValue("This worksheet contains a diagonal text watermark.");
            sheet.Cells["A2"].PutValue(DateTime.Now);
            sheet.Cells["A3"].PutValue("Feel free to edit the content.");

            // -----------------------------------------------------------------
            // 2. Define the font for the watermark: Times New Roman, 24‑pt.
            // -----------------------------------------------------------------
            RenderingFont watermarkFont = new RenderingFont("Times New Roman", 24);
            watermarkFont.Color = Color.Black;          // You can change the color if desired
            watermarkFont.Bold = false;
            watermarkFont.Italic = false;

            // -----------------------------------------------------------------
            // 3. Create the text watermark.
            // -----------------------------------------------------------------
            RenderingWatermark watermark = new RenderingWatermark("CONFIDENTIAL", watermarkFont)
            {
                // Rotate 45 degrees to make it diagonal.
                Rotation = 45,

                // Opacity is a value between 0 (transparent) and 1 (opaque).
                // 0.3f corresponds to 30% opacity.
                Opacity = 0.3f,

                // Center the watermark on the page.
                HAlignment = TextAlignmentType.Center,
                VAlignment = TextAlignmentType.Center,

                // Place the watermark behind the worksheet content.
                IsBackground = true
            };

            // -----------------------------------------------------------------
            // 4. Configure PDF save options and attach the watermark.
            // -----------------------------------------------------------------
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                Watermark = watermark
            };

            // -----------------------------------------------------------------
            // 5. Save the workbook as a PDF with the watermark applied.
            // -----------------------------------------------------------------
            string outputFile = "WatermarkedDemo.pdf";
            workbook.Save(outputFile, pdfOptions);

            Console.WriteLine($"Workbook successfully saved with diagonal watermark to '{outputFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while creating the watermark:");
            Console.WriteLine(ex.Message);
        }
    }
}