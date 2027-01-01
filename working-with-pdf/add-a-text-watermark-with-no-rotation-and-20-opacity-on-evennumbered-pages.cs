using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsWatermarkEvenPages
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a sample workbook (or load an existing one)
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate data to generate multiple pages when saved as PDF
                for (int row = 0; row < 200; row++)
                {
                    sheet.Cells[row, 0].PutValue($"Row {row + 1}");
                    sheet.Cells[row, 1].PutValue(row * 10);
                }

                // Adjust page setup so that the PDF will have several pages
                sheet.PageSetup.FitToPagesWide = 1;
                sheet.PageSetup.FitToPagesTall = 0; // let it flow to as many pages as needed

                // -----------------------------------------------------------------
                // 2. Create a text watermark (no rotation, 20% opacity)
                // -----------------------------------------------------------------
                RenderingFont watermarkFont = new RenderingFont("Arial", 48f)
                {
                    Bold = true,
                    Color = Color.Gray
                };

                RenderingWatermark watermark = new RenderingWatermark("CONFIDENTIAL", watermarkFont)
                {
                    Rotation = 0,                     // No rotation
                    Opacity = 0.2f,                   // 20% opacity (range 0‑1)
                    IsBackground = true,              // Place behind page contents
                    HAlignment = TextAlignmentType.Center,
                    VAlignment = TextAlignmentType.Center,
                    ScaleToPagePercent = 100          // Scale to full page width
                };

                // -----------------------------------------------------------------
                // 3. Configure PDF save options (global watermark)
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    Watermark = watermark
                };

                // -----------------------------------------------------------------
                // 4. Save the workbook as PDF
                // -----------------------------------------------------------------
                string outputPath = "EvenPagesWatermark.pdf";
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF saved successfully to '{outputPath}'.");
                Console.WriteLine("Watermark applied to the document.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}