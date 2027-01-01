// Title: Convert an Excel workbook to PDF with a semi‑transparent diagonal watermark using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add diagonal semi transparent watermark when exporting workbook to PDF | C# convert .xlsx to PDF with background text watermark using Aspose.Cells | Set watermark opacity and rotation in PdfSaveOptions with Aspose.Cells .NET | Create PDF/A‑1b compliant PDF from Excel and apply a watermark using Aspose.Cells | Apply RenderingWatermark to each page during Excel to PDF conversion in C#
// Tags: Aspose.Cells RenderingWatermark PDF export | C# Excel to PDF conversion with watermark | PdfSaveOptions watermark opacity Aspose.Cells | PDF/A-1b compliance Aspose.Cells export | Diagonal text watermark Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using System.Drawing;

// The example loads an Excel workbook, builds a RenderingWatermark with the text "CONFIDENTIAL" (Arial 48 pt, bold, gray, 45° rotation, 30% opacity, centered and placed behind content), attaches it to PdfSaveOptions (including optional PDF/A‑1b compliance), and saves the workbook as a PDF where the watermark appears on every page.
class Program
{
    static void Main(string[] args)
    {
        // Default file names – can be overridden via command‑line arguments
        string inputPath = "input.xlsx";
        string outputPath = "output.pdf";

        if (args.Length >= 1)
            inputPath = args[0];
        if (args.Length >= 2)
            outputPath = args[1];

        // Verify that the source workbook exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file not found – \"{inputPath}\"");
            return;
        }

        try
        {
            // Load the workbook from the specified file
            Workbook workbook = new Workbook(inputPath);

            // ------------------------------------------------------------
            // Create a semi‑transparent text watermark
            // ------------------------------------------------------------
            // Define the font used for the watermark text
            RenderingFont watermarkFont = new RenderingFont("Arial", 48f)
            {
                Bold = true,
                Color = Color.Gray   // Light gray works well for a watermark
            };

            // Build the watermark object (text + font)
            RenderingWatermark watermark = new RenderingWatermark("CONFIDENTIAL", watermarkFont)
            {
                // Center the watermark on each page
                HAlignment = TextAlignmentType.Center,
                VAlignment = TextAlignmentType.Center,

                // Rotate for a classic diagonal look
                Rotation = 45,

                // Opacity in the range [0,1]; 0.3 = 30 % opaque (70 % transparent)
                Opacity = 0.3f,

                // Place the watermark behind the page content
                IsBackground = true,

                // Scale to fill the page (100 % of page size)
                ScaleToPagePercent = 100
            };

            // ------------------------------------------------------------
            // Configure PDF save options and attach the watermark
            // ------------------------------------------------------------
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Optional: one PDF page per worksheet (set false to keep original pagination)
                OnePagePerSheet = false,

                // Optional: PDF/A‑1b compliance (remove if not required)
                Compliance = PdfCompliance.PdfA1b,

                // Attach the watermark
                Watermark = watermark
            };

            // Save the workbook as a PDF with the watermark applied
            workbook.Save(outputPath, pdfOptions);

            Console.WriteLine($"Success: Workbook \"{inputPath}\" converted to PDF with watermark at \"{outputPath}\"");
        }
        catch (Exception ex)
        {
            // Report any errors without swallowing them
            Console.WriteLine("An error occurred during conversion:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
