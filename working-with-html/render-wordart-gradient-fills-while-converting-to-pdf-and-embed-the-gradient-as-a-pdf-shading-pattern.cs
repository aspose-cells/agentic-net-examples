using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace WordArtGradientPdfDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output PDF file
            const string outputPdfPath = "WordArtGradient.pdf";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Add a WordArt shape
                // ------------------------------------------------------------
                // Parameters: style, text, topRow, top, leftColumn, left, height, width
                Shape wordArt = sheet.Shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle1,
                    "Gradient WordArt",
                    2,          // top row
                    20,         // top offset (pixels)
                    2,          // left column
                    20,         // left offset (pixels)
                    100,        // height (pixels)
                    400);       // width (pixels)

                // ------------------------------------------------------------
                // 2. Apply a two‑color gradient fill to the WordArt
                // ------------------------------------------------------------
                // FillFormat provides SetTwoColorGradient which works for shapes as well.
                // GradientStyleType.Vertical creates a top‑to‑bottom gradient.
                // Variant = 1 corresponds to the first variant in the Excel UI.
                wordArt.Fill.SetTwoColorGradient(
                    Color.FromArgb(255, 255, 0, 0),   // Red (start)
                    Color.FromArgb(255, 0, 0, 255),   // Blue (end)
                    GradientStyleType.Vertical,
                    1);

                // Ensure the shape uses the gradient fill (not a solid fill)
                wordArt.Fill.FillType = FillType.Gradient;

                // ------------------------------------------------------------
                // 3. Save the workbook as PDF with shading pattern embedding
                // ------------------------------------------------------------
                // PdfSaveOptions controls PDF rendering. By default Aspose.Cells
                // embeds gradient fills as PDF shading patterns when the PDF
                // compliance level allows it (PDF/A does not). We'll use the
                // default compliance (PDF/A is disabled) so the gradient is kept.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Optional: one page per worksheet for clarity
                    OnePagePerSheet = true,

                    // Ensure that the PDF is not forced to PDF/A (which would strip gradients)
                    Compliance = PdfCompliance.Pdf15
                };

                // Save the workbook to PDF
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"PDF file with WordArt gradient saved to: {Path.GetFullPath(outputPdfPath)}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}