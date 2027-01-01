using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace WordArtWatermarkPdfExport
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and add some sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Sample data
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["A2"].PutValue("Apples");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["A3"].PutValue("Bananas");
                sheet.Cells["B3"].PutValue(85);
                sheet.Cells["A4"].PutValue("Cherries");
                sheet.Cells["B4"].PutValue(60);

                // -----------------------------------------------------------------
                // 2. Add a WordArt shape that will act as a watermark.
                // -----------------------------------------------------------------
                // Parameters: style, text, topRow, top, leftColumn, left, height, width
                Shape watermark = sheet.Shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle1,   // preset style
                    "CONFIDENTIAL",                     // watermark text
                    0,  // topRow (first row)
                    0,  // top offset in pixels
                    0,  // leftColumn (first column)
                    0,  // left offset in pixels
                    200, // height in pixels
                    800  // width in pixels
                );

                // Verify that the shape is indeed WordArt
                if (watermark.IsWordArt)
                {
                    // Make the text semi‑transparent
                    watermark.Fill.Transparency = 0.7; // 0 = opaque, 1 = fully transparent

                    // Rotate the watermark for a typical diagonal appearance
                    watermark.RotationAngle = -45; // degrees

                    // Set the text color (light gray works well)
                    watermark.Font.Color = Color.Gray;

                    // Send the shape to the back so cell data appears on top
                    // Use ZOrderPosition (lower values are behind)
                    watermark.ZOrderPosition = 0;

                    // Ensure the shape is visible
                    watermark.IsHidden = false;
                }
                else
                {
                    Console.WriteLine("The created shape is not recognized as WordArt.");
                }

                // -----------------------------------------------------------------
                // 3. Configure PDF save options.
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Ensure each worksheet is rendered on a single page (optional)
                    OnePagePerSheet = false,

                    // Preserve the appearance of WordArt (no extra processing needed)
                    Compliance = PdfCompliance.PdfA1b
                };

                // -----------------------------------------------------------------
                // 4. Save the workbook as PDF.
                // -----------------------------------------------------------------
                string outputPdfPath = "WorkbookWithWatermark.pdf";
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"PDF successfully saved to '{outputPdfPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}