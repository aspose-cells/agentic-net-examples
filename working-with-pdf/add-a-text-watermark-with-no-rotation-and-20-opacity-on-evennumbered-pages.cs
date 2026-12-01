// Title: Add a centered, non‑rotated text watermark with 20% opacity to a PDF created from an Excel workbook using Aspose.Cells for .NET
// Common Searches: c# aspocells add centered text watermark with 20% opacity when saving workbook as pdf | how to set renderingwatermark opacity to 0.2 in Aspose.Cells | apply non‑rotated background watermark to PDF generated from Excel with Aspose.Cells | Aspose.Cells limitation for watermark on even‑numbered pages only | save Excel as PDF with red CONFIDENTIAL watermark using Aspose.Cells .NET
// Tags: Aspose.Cells RenderingWatermark opacity setting | Aspose.Cells PDFSaveOptions watermark configuration | C# add centered text watermark to PDF | Aspose.Cells non‑rotated watermark on PDF | Aspose.Cells even‑page watermark limitation | Aspose.Cells Excel to PDF watermark example

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsWatermarkExample
{
    // The sample loads an Excel workbook, creates a RenderingWatermark with the text "CONFIDENTIAL" using a bold 48‑point Arial red font, sets Rotation to 0, Opacity to 0.2, centers it horizontally and vertically, scales it to the full page, and marks it as a background element. The watermark is assigned to PdfSaveOptions.Watermark and the workbook is saved as a PDF. Aspose.Cells does not provide a direct API to restrict the watermark to even‑numbered pages, so the watermark appears on all pages.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            const string inputPath = "input.xlsx";
            const string outputPath = "output.pdf";

            // Verify that the input workbook exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // -----------------------------------------------------------------
                // Create a text watermark
                // -----------------------------------------------------------------
                // Define the font for the watermark text
                RenderingFont watermarkFont = new RenderingFont("Arial", 48f)
                {
                    Bold = true,
                    Color = Color.Red,
                    Italic = false
                };

                // Create the watermark instance with the desired text and font
                RenderingWatermark watermark = new RenderingWatermark("CONFIDENTIAL", watermarkFont)
                {
                    // No rotation
                    Rotation = 0,

                    // 20% opacity (value range 0‑1)
                    Opacity = 0.2f,

                    // Center the watermark on the page
                    HAlignment = TextAlignmentType.Center,
                    VAlignment = TextAlignmentType.Center,

                    // Scale to the full page size (optional, can be adjusted)
                    ScaleToPagePercent = 100,

                    // Place the watermark behind the page content
                    IsBackground = true
                };

                // -----------------------------------------------------------------
                // Configure PDF save options
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions();

                // Apply the watermark to the PDF.
                // Aspose.Cells does not provide a direct property for even‑page only watermarks,
                // so the watermark will be applied to all pages.
                pdfOptions.Watermark = watermark;

                // Save the workbook as PDF with the configured watermark
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Successfully saved PDF with watermark to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
