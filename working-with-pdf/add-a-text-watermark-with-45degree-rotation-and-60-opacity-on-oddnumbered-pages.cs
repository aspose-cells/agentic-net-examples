using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsWatermarkDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input workbook path
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file not found at '{inputPath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Create a rendering font for the watermark text
                RenderingFont watermarkFont = new RenderingFont("Calibri", 48f)
                {
                    Bold = true,
                    Italic = true,
                    Color = Color.DarkGray
                };

                // Create the text watermark
                RenderingWatermark watermark = new RenderingWatermark("CONFIDENTIAL", watermarkFont)
                {
                    Rotation = 45,                 // 45‑degree rotation
                    Opacity = 0.6f,                // 60% opacity (range 0‑1)
                    HAlignment = TextAlignmentType.Center,
                    VAlignment = TextAlignmentType.Center,
                    IsBackground = false,          // Place watermark in front of content
                    ScaleToPagePercent = 100       // Scale to full page width
                };

                // Configure PDF save options with the watermark
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    Watermark = watermark
                };

                // Define output file name
                string outputPath = Path.Combine(Path.GetDirectoryName(inputPath) ?? string.Empty, "output.pdf");

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as PDF with the configured watermark
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF saved successfully with watermark: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}