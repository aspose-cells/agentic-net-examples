using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsPdfConversion
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath;
            string outputPath;

            if (args.Length >= 2)
            {
                inputPath = args[0];
                outputPath = args[1];
            }
            else
            {
                // Default file names in the executable directory
                string exeDir = AppDomain.CurrentDomain.BaseDirectory;
                inputPath = Path.Combine(exeDir, "input.xlsx");
                outputPath = Path.Combine(exeDir, "output.pdf");
                Console.WriteLine("Usage: AsposeCellsPdfConversion.exe <input.xlsx> <output.pdf>");
                Console.WriteLine("No arguments supplied. Falling back to default files:");
                Console.WriteLine($"  Input : {inputPath}");
                Console.WriteLine($"  Output: {outputPath}");
            }

            // Validate input file
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file not found at '{inputPath}'.");
                return;
            }

            try
            {
                // Load the workbook from the XLSX file
                Workbook workbook = new Workbook(inputPath);

                // Configure PDF save options (default scaling is used automatically)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Render Office Add‑Ins if supported by the library version.
                    // The property is not available in older versions, so we rely on default behavior.
                };

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as PDF with the specified options
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Successfully converted '{inputPath}' to PDF.");
                Console.WriteLine($"PDF saved at: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}