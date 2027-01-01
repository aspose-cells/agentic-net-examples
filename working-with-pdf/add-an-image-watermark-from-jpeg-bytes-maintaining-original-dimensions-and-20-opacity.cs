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
            // Path to the JPEG image that will be used as a watermark.
            // You can pass the path as the first command‑line argument or edit the default value.
            string jpegPath = args.Length > 0 ? args[0] : "watermark.jpg";

            if (!File.Exists(jpegPath))
            {
                Console.WriteLine($"Error: JPEG file not found at \"{jpegPath}\".");
                return;
            }

            byte[] jpegBytes;
            try
            {
                jpegBytes = File.ReadAllBytes(jpegPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error reading JPEG file: {ex.Message}");
                return;
            }

            // Create a new workbook and add some sample data.
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "DemoSheet";

            // Populate a few cells so the PDF has visible content.
            sheet.Cells["A1"].PutValue("Aspose.Cells Watermark Demo");
            sheet.Cells["A2"].PutValue("This worksheet demonstrates adding an image watermark from JPEG bytes.");
            sheet.Cells["A4"].PutValue("Data:");
            sheet.Cells["A5"].PutValue("Item");
            sheet.Cells["B5"].PutValue("Quantity");
            sheet.Cells["A6"].PutValue("Apples");
            sheet.Cells["B6"].PutValue(120);
            sheet.Cells["A7"].PutValue("Oranges");
            sheet.Cells["B7"].PutValue(85);
            sheet.Cells["A8"].PutValue("Bananas");
            sheet.Cells["B8"].PutValue(150);

            // Create the RenderingWatermark from the JPEG byte array.
            RenderingWatermark watermark = new RenderingWatermark(jpegBytes);

            // Set watermark properties:
            // - Opacity 0.2 (20%)
            // - Keep original dimensions (ScaleToPagePercent = 100)
            // - Place it behind the page content.
            // - Center it horizontally and vertically.
            watermark.Opacity = 0.2f;                 // 20% opacity
            watermark.ScaleToPagePercent = 100;      // original size relative to page
            watermark.IsBackground = true;           // render behind page contents
            watermark.HAlignment = TextAlignmentType.Center;
            watermark.VAlignment = TextAlignmentType.Center;

            // Prepare PDF save options and assign the watermark.
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                Watermark = watermark,
                OnePagePerSheet = false   // keep default pagination
            };

            // Define output PDF file name.
            string outputPdf = "WorkbookWithWatermark.pdf";

            try
            {
                workbook.Save(outputPdf, pdfOptions);
                Console.WriteLine($"Workbook saved successfully with watermark to \"{outputPdf}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving PDF: {ex.Message}");
            }
        }
    }
}