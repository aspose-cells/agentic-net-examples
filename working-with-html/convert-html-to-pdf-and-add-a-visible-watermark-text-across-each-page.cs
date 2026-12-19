// Title: Convert HTML to PDF with a diagonal semi‑transparent text watermark using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells convert HTML file to PDF with custom watermark | How to add a diagonal red text watermark when saving PDF from HTML in Aspose.Cells | Aspose.Cells PdfSaveOptions watermark rotation opacity example in C# | Render HTML as a workbook and apply RenderingWatermark before PDF export using Aspose.Cells | Set watermark alignment and scale in Aspose.Cells PDF conversion C#
// Tags: Aspose.Cells HTML to PDF | RenderingWatermark C# example | PdfSaveOptions watermark settings | diagonal semi‑transparent watermark | load HTML workbook Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using System.Drawing;

namespace HtmlToPdfWithWatermark
{
    // The sample loads an HTML file into an Aspose.Cells Workbook, creates a RenderingFont and a RenderingWatermark with centered, rotated, semi‑transparent text, assigns the watermark to PdfSaveOptions, and saves the workbook as a PDF where the watermark appears on every page.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: HtmlToPdfWithWatermark <inputHtmlPath> <outputPdfPath> [watermarkText]");
                return;
            }

            string inputHtmlPath = args[0];
            string outputPdfPath = args[1];
            string watermarkText = args.Length >= 3 ? args[2] : "CONFIDENTIAL";

            // Verify input file exists
            if (!File.Exists(inputHtmlPath))
            {
                Console.WriteLine($"Error: Input HTML file not found: {inputHtmlPath}");
                return;
            }

            try
            {
                // Load the HTML file into a workbook
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Html);
                Workbook workbook = new Workbook(inputHtmlPath, loadOptions);

                // Create a font for the watermark
                RenderingFont watermarkFont = new RenderingFont("Arial", 48f)
                {
                    Bold = true,
                    Color = Color.Red,
                    Italic = true
                };

                // Create the watermark object using text and the font
                RenderingWatermark watermark = new RenderingWatermark(watermarkText, watermarkFont)
                {
                    // Center the watermark on each page
                    HAlignment = TextAlignmentType.Center,
                    VAlignment = TextAlignmentType.Center,

                    // Rotate for a typical diagonal watermark
                    Rotation = 45,

                    // Make it semi‑transparent
                    Opacity = 0.25f,

                    // Scale to cover most of the page
                    ScaleToPagePercent = 80,

                    // Place it in front of the content (set to false for background)
                    IsBackground = false
                };

                // Configure PDF save options and attach the watermark
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    Watermark = watermark,
                    // Optional: one PDF page per worksheet (set to false to keep original pagination)
                    OnePagePerSheet = false
                };

                // Save the workbook as PDF with the watermark applied
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"Successfully converted '{inputHtmlPath}' to PDF with watermark.");
                Console.WriteLine($"Output file: {outputPdfPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
