// Title: How to add a semi‑transparent diagonal watermark to every page when converting Excel to PDF using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add semi transparent watermark to PDF pages | Set diagonal text watermark opacity in PdfSaveOptions with Aspose.Cells | RenderingWatermark example for Excel to PDF conversion in .NET | Apply CONFIDENTIAL watermark to each page of a PDF generated from Excel | Configure PdfSaveOptions Watermark property in Aspose.Cells C#
// Tags: Aspose.Cells RenderingWatermark PDF opacity | C# diagonal watermark with Aspose.Cells | Excel to PDF conversion semi transparent watermark | PdfSaveOptions Watermark configuration Aspose.Cells | Aspose.Cells watermark text rotation example

using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The sample loads an Excel workbook, creates a bold Arial font, defines a RenderingWatermark with the text "CONFIDENTIAL" centered, rotated 45°, and 30 % opacity, assigns this watermark to PdfSaveOptions, and saves the workbook as a PDF where the watermark appears on every page.
class Program
{
    static void Main(string[] args)
    {
        // Default file names – can be overridden via command‑line arguments
        string inputPath = "input.xlsx";
        string outputPath = "output.pdf";

        if (args.Length > 0)
            inputPath = args[0];
        if (args.Length > 1)
            outputPath = args[1];

        // Verify that the input Excel file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file not found – \"{inputPath}\"");
            return;
        }

        try
        {
            // Load the workbook from the Excel file
            Workbook workbook = new Workbook(inputPath);

            // Create a font for the watermark text
            RenderingFont watermarkFont = new RenderingFont("Arial", 48f)
            {
                Bold = true,
                Color = Color.Blue   // Base color; actual transparency is controlled by Opacity
            };

            // Create a text watermark
            RenderingWatermark watermark = new RenderingWatermark("CONFIDENTIAL", watermarkFont)
            {
                HAlignment = TextAlignmentType.Center,
                VAlignment = TextAlignmentType.Center,
                Rotation = 45,          // Rotate the watermark for visual effect
                Opacity = 0.3f,        // 30 % opacity → semi‑transparent
                IsBackground = false   // Render on top of page contents
            };

            // Configure PDF save options and attach the watermark
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                Watermark = watermark
            };

            // Save the workbook as a PDF with the watermark applied to every page
            workbook.Save(outputPath, pdfOptions);

            Console.WriteLine($"PDF successfully saved to \"{outputPath}\" with watermark.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}
