// Title: Convert an Excel workbook to PDF with a semi‑transparent diagonal text watermark using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add diagonal semi transparent watermark when saving workbook as PDF | Aspose.Cells PDFSaveOptions watermark opacity example in .NET | How to apply a text watermark to each page of a PDF generated from Excel with Aspose.Cells | Render a CONFIDENTIAL watermark on Excel to PDF conversion using Aspose.Cells C# | Set watermark as foreground or background in Aspose.Cells PDF conversion
// Tags: Aspose.Cells PDFSaveOptions watermark | RenderingWatermark opacity Aspose.Cells | Excel to PDF conversion with transparency | C# render diagonal text watermark | semi transparent PDF watermark .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using System.Drawing;

// The sample loads an Excel workbook, creates a semi‑transparent diagonal "CONFIDENTIAL" text watermark with RenderingWatermark, assigns it to PdfSaveOptions, and saves the workbook as a PDF where the watermark appears on every page.
class Program
{
    static void Main()
    {
        // Paths for input workbook and output PDF
        const string inputPath = "input.xlsx";
        const string outputPath = "output.pdf";

        // Verify that the input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file not found at \"{inputPath}\".");
            return;
        }

        try
        {
            // Load the workbook from the specified file
            Workbook workbook = new Workbook(inputPath);

            // ------------------------------------------------------------
            // Create a semi‑transparent text watermark
            // ------------------------------------------------------------
            // Define the font for the watermark text
            RenderingFont watermarkFont = new RenderingFont("Arial", 72)
            {
                Bold = true,
                Color = Color.Gray   // Base color; actual transparency is set via Opacity
            };

            // Instantiate the watermark with the desired text and font
            RenderingWatermark watermark = new RenderingWatermark("CONFIDENTIAL", watermarkFont)
            {
                // Position the watermark in the centre of each page
                HAlignment = TextAlignmentType.Center,
                VAlignment = TextAlignmentType.Center,

                // Rotate the watermark for a diagonal appearance
                Rotation = 45,

                // Set opacity to 30% (range 0.0 – 1.0)
                Opacity = 0.3f,

                // Scale the watermark to occupy roughly half the page width
                ScaleToPagePercent = 50,

                // Render the watermark on top of page contents (set true for background)
                IsBackground = false
            };

            // ------------------------------------------------------------
            // Configure PDF save options and attach the watermark
            // ------------------------------------------------------------
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                Watermark = watermark,
                // Preserve the original sheet pagination; change to true if you want one page per sheet
                OnePagePerSheet = false
            };

            // Save the workbook as a PDF with the watermark applied
            workbook.Save(outputPath, pdfOptions);

            Console.WriteLine($"Success: Workbook converted to PDF with watermark at \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Exception occurred: {ex.Message}");
        }
    }
}
