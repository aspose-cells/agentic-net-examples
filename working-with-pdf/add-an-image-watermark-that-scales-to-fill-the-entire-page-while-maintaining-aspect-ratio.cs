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
            // Path to the image that will be used as a watermark.
            const string imagePath = "watermark.png";

            // Verify that the image file exists.
            if (!File.Exists(imagePath))
            {
                Console.WriteLine($"Error: Image file not found at path \"{imagePath}\".");
                return;
            }

            // Load the image bytes.
            byte[] imageData;
            try
            {
                imageData = File.ReadAllBytes(imagePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error reading image file: {ex.Message}");
                return;
            }

            // Create a new workbook and add some sample data.
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Demo";

            // Populate a few rows so the PDF has visible content.
            for (int row = 0; row < 20; row++)
            {
                for (int col = 0; col < 5; col++)
                {
                    sheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                }
            }

            // Create the image watermark.
            RenderingWatermark watermark = new RenderingWatermark(imageData);

            // Configure the watermark to fill the entire page while preserving aspect ratio.
            // ScaleToPagePercent = 100 means the image will be scaled to the maximum size that fits
            // within the page bounds, preserving its original aspect ratio.
            watermark.ScaleToPagePercent = 100;

            // Center the watermark both horizontally and vertically.
            watermark.HAlignment = TextAlignmentType.Center;
            watermark.VAlignment = TextAlignmentType.Center;

            // Place the watermark behind the page content (optional, set to true for background).
            watermark.IsBackground = true;

            // Optional: set opacity (0 = fully transparent, 1 = fully opaque).
            watermark.Opacity = 0.3f;

            // Create PDF save options and assign the watermark.
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Apply the watermark.
                Watermark = watermark,

                // Ensure each worksheet is saved on a separate page (default behavior).
                OnePagePerSheet = true
            };

            // Define output file name.
            const string outputPath = "WorkbookWithImageWatermark.pdf";

            // Save the workbook as PDF with the configured watermark.
            try
            {
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"Workbook saved successfully with image watermark to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }
    }
}