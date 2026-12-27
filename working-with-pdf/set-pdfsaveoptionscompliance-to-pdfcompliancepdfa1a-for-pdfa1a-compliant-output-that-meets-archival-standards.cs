using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace PdfA1aExport
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath;
            string outputPath;

            if (args.Length >= 1)
            {
                inputPath = args[0];
                outputPath = args.Length >= 2 ? args[1] : Path.ChangeExtension(inputPath, ".pdf");
            }
            else
            {
                // Default sample files (ensure they exist in the executable directory)
                inputPath = "sample.xlsx";
                outputPath = "sample_PdfA1a.pdf";
            }

            try
            {
                // Validate input file
                if (!File.Exists(inputPath))
                {
                    Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Create PDF save options and set PDF/A‑1a compliance
                PdfSaveOptions saveOptions = new PdfSaveOptions
                {
                    Compliance = PdfCompliance.PdfA1a
                };

                // Save the workbook as PDF/A‑1a
                workbook.Save(outputPath, saveOptions);

                Console.WriteLine($"Successfully saved PDF/A‑1a file to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}