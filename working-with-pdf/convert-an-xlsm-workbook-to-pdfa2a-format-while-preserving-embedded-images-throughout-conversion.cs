using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfAConversion
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: AsposeCellsPdfAConversion <input_xlsm_path> <output_pdf_path>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Ensure the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook (macros are ignored automatically)
                Workbook workbook = new Workbook(inputPath);

                // Configure PDF save options for PDF/A‑2a compliance
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Set PDF/A compliance level to PDF/A‑2a
                    Compliance = PdfCompliance.PdfA2a,

                    // Do not force one page per sheet (preserve original layout)
                    OnePagePerSheet = false
                };

                // Save the workbook as PDF/A‑2a
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Successfully converted \"{Path.GetFileName(inputPath)}\" to PDF/A‑2a:");
                Console.WriteLine($"Output file: {outputPath}");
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