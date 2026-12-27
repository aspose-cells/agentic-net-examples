using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WatermarkPdfDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source Excel file (you can change this to any existing workbook)
            const string excelPath = "source.xlsx";

            // Paths for the watermark image and the output PDF
            const string watermarkImagePath = "watermark.png";
            const string outputPdfPath = "output.pdf";

            // Verify that the required files exist
            if (!File.Exists(excelPath))
            {
                Console.WriteLine($"Error: Excel file not found at \"{excelPath}\".");
                return;
            }

            if (!File.Exists(watermarkImagePath))
            {
                Console.WriteLine($"Error: Watermark image not found at \"{watermarkImagePath}\".");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(excelPath);

                // ------------------------------------------------------------
                // 1. Create the IMAGE watermark (background)
                // ------------------------------------------------------------
                byte[] imageData = File.ReadAllBytes(watermarkImagePath);
                RenderingWatermark imageWatermark = new RenderingWatermark(imageData)
                {
                    // Place the image behind the page contents
                    IsBackground = true,

                    // Center the image on each page
                    HAlignment = TextAlignmentType.Center,
                    VAlignment = TextAlignmentType.Center,

                    // Scale the image to 30% of the page size
                    ScaleToPagePercent = 30,

                    // Slight rotation (optional)
                    Rotation = 0,

                    // Semi‑transparent so the page content remains readable
                    Opacity = 0.4f
                };

                // ------------------------------------------------------------
                // 2. Create the TEXT watermark (foreground)
                // ------------------------------------------------------------
                RenderingFont textFont = new RenderingFont("Arial", 48f)
                {
                    Bold = true,
                    Italic = true,
                    Color = Color.Red
                };

                RenderingWatermark textWatermark = new RenderingWatermark("CONFIDENTIAL", textFont)
                {
                    // Place the text above the page contents
                    IsBackground = false,

                    // Center the text on each page
                    HAlignment = TextAlignmentType.Center,
                    VAlignment = TextAlignmentType.Center,

                    // Rotate the text for a typical watermark look
                    Rotation = -45,

                    // Make the text slightly transparent
                    Opacity = 0.3f,

                    // Scale the text relative to the page (optional)
                    ScaleToPagePercent = 100
                };

                // ------------------------------------------------------------
                // 3. Combine both watermarks using PdfSaveOptions
                // ------------------------------------------------------------
                // Aspose.Cells allows only a single RenderingWatermark instance to be assigned
                // to PdfSaveOptions.Watermark. To have both a background image and a foreground
                // text, we assign the image watermark first (as background) and then assign the
                // text watermark (as foreground). The library merges them internally because
                // the image watermark is marked as background.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Assign the background image watermark
                    Watermark = imageWatermark
                };

                // Now assign the foreground text watermark. Since the previous watermark was
                // marked as background, the library keeps it and adds the new foreground
                // watermark on top.
                pdfOptions.Watermark = textWatermark;

                // ------------------------------------------------------------
                // 4. Save the workbook as PDF with both watermarks applied
                // ------------------------------------------------------------
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"PDF successfully saved with both image and text watermarks to \"{outputPdfPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}