// Title: Overlay a diagonal "Confidential" watermark at the bottom of each PDF page using Aspose.Cells in C#
// Common Searches: C# Aspose.Cells add diagonal confidential watermark to PDF export | How to set bottom-aligned watermark when saving workbook as PDF with Aspose.Cells | Aspose.Cells RenderingWatermark rotation opacity example in .NET | Apply semi‑transparent text watermark to every page of a PDF generated from Excel | Configure PdfSaveOptions watermark properties in Aspose.Cells for .NET
// Tags: Aspose.Cells PDF watermark rendering | RenderingWatermark bottom alignment C# | PdfSaveOptions watermark configuration Aspose.Cells | Diagonal text overlay Aspose.Cells | Confidential watermark Excel to PDF | C# semi‑transparent watermark Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The sample creates a workbook, fills it with rows to span multiple pages, defines a red Arial font with 80% opacity, builds a RenderingWatermark containing the text "Confidential" rotated -45°, vertically aligned to the bottom and centered horizontally, assigns the watermark to PdfSaveOptions, and saves the workbook as a PDF where each page displays the diagonal watermark.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a sample workbook (or load an existing one)
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate the sheet with enough rows to generate several PDF pages
            for (int i = 0; i < 300; i++)
            {
                sheet.Cells[i, 0].PutValue($"Row {i + 1}");
            }

            // -----------------------------------------------------------------
            // 2. Configure PDF save options with a watermark that appears at the
            //    bottom of every page.
            // -----------------------------------------------------------------
            // Create a font for the watermark text
            RenderingFont watermarkFont = new RenderingFont("Arial", 36)
            {
                Color = Color.FromArgb(80, Color.Red),
                Bold = true
            };

            // Create the watermark using the text and font
            RenderingWatermark watermark = new RenderingWatermark("Confidential", watermarkFont)
            {
                Rotation = -45,                         // Diagonal orientation
                VAlignment = TextAlignmentType.Bottom, // Position at bottom
                HAlignment = TextAlignmentType.Center, // Center horizontally
                Opacity = 0.5f                         // Semi‑transparent
            };

            // Apply the watermark to PDF save options
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                Watermark = watermark
            };

            // -----------------------------------------------------------------
            // 3. Save the workbook as PDF using the configured options.
            // -----------------------------------------------------------------
            string outputFile = "ConfidentialOutput.pdf";
            workbook.Save(outputFile, pdfOptions);

            Console.WriteLine($"PDF generated successfully: {outputFile}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
