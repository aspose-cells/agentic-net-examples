using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;   // Required for PdfCompliance enum

namespace RenderOfficeAddInsToPdf
{
    class Program
    {
        static void Main(string[] args)
        {
            // Expected arguments: <input.xls> <output.pdf>
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: RenderOfficeAddInsToPdf <input.xls> <output.pdf>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Verify input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the XLS workbook
                Workbook workbook = new Workbook(inputPath);

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Optional settings
                    OnePagePerSheet = false,
                    Compliance = PdfCompliance.PdfA1b   // PDF/A‑1b compliance
                };

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as PDF using the configured options
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine("Conversion succeeded.");
                Console.WriteLine($"Input  : {inputPath}");
                Console.WriteLine($"Output : {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}