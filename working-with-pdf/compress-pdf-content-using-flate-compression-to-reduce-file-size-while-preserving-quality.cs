using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace PdfCompressionDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: PdfCompressionDemo <input_excel_path> <output_pdf_path>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file not found at '{inputPath}'.");
                return;
            }

            try
            {
                // Load the workbook from the specified Excel file
                Workbook workbook = new Workbook(inputPath);

                // Create PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions();

                // Set Flate compression for all PDF streams (text, graphics, etc.)
                // This reduces file size while preserving visual quality.
                pdfOptions.PdfCompression = PdfCompressionCore.Flate;

                // Optional: keep image quality high by disabling image resampling.
                // If you want to downsample large images, you can use SetImageResample.
                // Example (commented out):
                // pdfOptions.SetImageResample(150, 90); // 150 PPI, 90% JPEG quality

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as PDF using the configured options
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF successfully saved to '{outputPath}' with Flate compression.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during PDF conversion:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}