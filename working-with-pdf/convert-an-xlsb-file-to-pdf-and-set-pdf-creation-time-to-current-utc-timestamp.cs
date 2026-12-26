using System;
using System.IO;
using Aspose.Cells;

namespace XlsbToPdfConverter
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: XlsbToPdfConverter <input.xlsb> [output.pdf]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length >= 2 ? args[1] : Path.ChangeExtension(inputPath, ".pdf");

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file '{inputPath}' not found.");
                return;
            }

            try
            {
                // Load the XLSB workbook
                Workbook workbook = new Workbook(inputPath);

                // Prepare PDF save options with the current UTC creation time
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    CreatedTime = DateTime.UtcNow // Set PDF creation time to UTC now
                };

                // Save the workbook as PDF using the specified options
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Successfully converted '{inputPath}' to PDF.");
                Console.WriteLine($"PDF saved to: {outputPath}");
                Console.WriteLine($"PDF creation time set to UTC: {pdfOptions.CreatedTime:O}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}