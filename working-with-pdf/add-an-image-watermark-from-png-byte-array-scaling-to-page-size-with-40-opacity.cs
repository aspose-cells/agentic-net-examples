using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using System.Drawing;

namespace AsposeCellsWatermarkDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the PNG image that will be used as a watermark
            const string watermarkImagePath = "watermark.png";

            // Verify that the watermark image exists
            if (!File.Exists(watermarkImagePath))
            {
                Console.WriteLine($"Error: Watermark image file not found at path \"{watermarkImagePath}\".");
                return;
            }

            // Load the PNG image into a byte array
            byte[] watermarkBytes;
            try
            {
                watermarkBytes = File.ReadAllBytes(watermarkImagePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error reading watermark image: {ex.Message}");
                return;
            }

            // Create a new workbook and add some sample data
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "DemoSheet";

            // Populate the worksheet with sample data
            sheet.Cells["A1"].PutValue("Aspose.Cells Watermark Demo");
            sheet.Cells["A2"].PutValue("This worksheet will be saved as PDF with an image watermark.");
            for (int row = 4; row <= 10; row++)
            {
                sheet.Cells[row, 0].PutValue($"Row {row - 3}");
                sheet.Cells[row, 1].PutValue(row * 10);
            }

            // Create the RenderingWatermark from the PNG byte array
            RenderingWatermark watermark = new RenderingWatermark(watermarkBytes);

            // Configure watermark properties
            watermark.IsBackground = true;               // Place behind page contents
            watermark.Opacity = 0.4f;                    // 40% opacity (range 0..1)
            watermark.ScaleToPagePercent = 100;          // Scale to fill the entire page
            watermark.HAlignment = TextAlignmentType.Center;
            watermark.VAlignment = TextAlignmentType.Center;
            watermark.Rotation = 0;                      // No rotation; adjust if desired

            // Prepare PDF save options and assign the watermark
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                Watermark = watermark,
                OnePagePerSheet = true   // Optional: each worksheet on a single PDF page
            };

            // Define output PDF file name
            const string outputPdfPath = "WatermarkedOutput.pdf";

            // Save the workbook as PDF with the configured watermark
            try
            {
                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"PDF saved successfully with watermark at \"{outputPdfPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving PDF: {ex.Message}");
            }
        }
    }
}