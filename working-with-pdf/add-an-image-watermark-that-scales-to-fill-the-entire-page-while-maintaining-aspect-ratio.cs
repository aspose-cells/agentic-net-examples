// Title: Create a full‑page image watermark that preserves aspect ratio when exporting a workbook to PDF with Aspose.Cells for .NET
// Common Searches: how to export a workbook to PDF with a full‑page image watermark using Aspose.Cells C# | scale image watermark to fill PDF page while keeping aspect ratio in Aspose.Cells | set background image watermark behind worksheet content in PDF output Aspose.Cells | adjust watermark opacity and alignment when saving Excel to PDF with Aspose.Cells | apply RenderingWatermark to PdfSaveOptions in C#
// Tags: full page watermark rendering Aspose.Cells | watermark background behind worksheet PDF | aspect‑ratio preserving watermark export | PdfSaveOptions watermark settings | watermark opacity alignment C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The example loads a PNG image, creates a workbook with sample data, builds a RenderingWatermark from the image bytes, configures it as a background watermark centered on the page, scales it to fill the page while maintaining its original aspect ratio, sets 30 % opacity, attaches the watermark to PdfSaveOptions, and saves the workbook as a PDF.
class Program
{
    static void Main()
    {
        // Path to the image that will be used as a watermark.
        const string imagePath = "watermark.png";

        // Path where the resulting PDF will be saved.
        const string outputPath = "WorkbookWithWatermark.pdf";

        // Verify that the image file exists.
        if (!File.Exists(imagePath))
        {
            Console.WriteLine($"Error: Image file not found at '{imagePath}'.");
            return;
        }

        try
        {
            // Load the image bytes.
            byte[] imageData = File.ReadAllBytes(imagePath);

            // -----------------------------------------------------------------
            // 1. Create a workbook and add some sample content.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Demo";

            sheet.Cells["A1"].PutValue("This workbook contains an image watermark that fills the entire page.");
            sheet.Cells["A2"].PutValue("The watermark maintains its original aspect ratio.");
            sheet.Cells["A3"].PutValue("You can add more data here as needed.");

            // -----------------------------------------------------------------
            // 2. Create an image watermark.
            // -----------------------------------------------------------------
            RenderingWatermark watermark = new RenderingWatermark(imageData);

            // Place the watermark behind the worksheet content.
            watermark.IsBackground = true;

            // Center the watermark horizontally and vertically.
            watermark.HAlignment = TextAlignmentType.Center;
            watermark.VAlignment = TextAlignmentType.Center;

            // Scale the watermark to fill the page while preserving aspect ratio.
            // 100% means the watermark will be as large as possible without cropping.
            watermark.ScaleToPagePercent = 100;

            // Optional: make the watermark semi‑transparent.
            watermark.Opacity = 0.3f;

            // -----------------------------------------------------------------
            // 3. Configure PDF save options and attach the watermark.
            // -----------------------------------------------------------------
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                Watermark = watermark
            };

            // -----------------------------------------------------------------
            // 4. Save the workbook as a PDF with the watermark applied.
            // -----------------------------------------------------------------
            workbook.Save(outputPath, pdfOptions);

            Console.WriteLine($"Success: Workbook saved with watermark to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Exception occurred: {ex.Message}");
        }
    }
}
