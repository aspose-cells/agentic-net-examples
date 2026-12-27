using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WatermarkPdfExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (default values)
            string inputPath = "input.xlsx";
            string outputPath = "output.pdf";

            // Allow overriding via command‑line arguments
            if (args.Length >= 1)
                inputPath = args[0];
            if (args.Length >= 2)
                outputPath = args[1];

            // Verify that the input file exists before attempting to load it
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            try
            {
                // Load the workbook from the specified file
                using (Workbook workbook = new Workbook(inputPath))
                {
                    // Create a rendering font for the watermark
                    RenderingFont font = new RenderingFont("Arial", 48)
                    {
                        Bold = true,
                        Color = System.Drawing.Color.Red
                    };

                    // Create a text watermark with the desired properties
                    RenderingWatermark watermark = new RenderingWatermark("CONFIDENTIAL", font)
                    {
                        Rotation = -45,          // Diagonal rotation
                        Opacity = 0.5f,          // 50% transparent
                        IsBackground = false    // Draw on top of content
                    };

                    // Configure PDF save options to include the watermark
                    PdfSaveOptions saveOptions = new PdfSaveOptions
                    {
                        Watermark = watermark
                    };

                    // Save the workbook as PDF with the watermark applied
                    workbook.Save(outputPath, saveOptions);

                    Console.WriteLine($"Workbook \"{inputPath}\" has been saved as PDF with watermark to \"{outputPath}\".");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}