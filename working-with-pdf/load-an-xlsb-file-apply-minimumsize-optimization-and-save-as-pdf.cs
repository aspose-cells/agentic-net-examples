using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsXlsbToPdf
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: AsposeCellsXlsbToPdf <input.xlsb> <output.pdf>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the XLSB workbook
                Workbook workbook = new Workbook(inputPath);

                // Configure PDF save options with MinimumSize optimization
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // MinimumSize reduces the file size at the cost of image quality.
                    OptimizationType = PdfOptimizationType.MinimumSize
                };

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as PDF using the configured options
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Successfully converted \"{Path.GetFileName(inputPath)}\" to PDF.");
                Console.WriteLine($"Output file: {outputPath}");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing
                Console.WriteLine("An error occurred while converting the file:");
                Console.WriteLine(ex.Message);
                Console.WriteLine("Stack Trace:");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}