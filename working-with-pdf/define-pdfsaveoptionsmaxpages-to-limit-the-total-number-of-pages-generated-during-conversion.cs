using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace PdfMaxPagesDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "input.xlsx");
            string outputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "output_limited.pdf");

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file not found at '{inputPath}'. Please ensure the file exists.");
                return;
            }

            try
            {
                // Load the workbook from the input Excel file
                Workbook workbook = new Workbook(inputPath);

                // Configure PDF save options.
                // Note: The MaxPages property is not available in the current Aspose.Cells version.
                // To limit pages you would need to manipulate the workbook (e.g., hide sheets) before saving.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example: set compliance if needed (e.g., PDF/A-1b)
                    // Compliance = PdfCompliance.PdfA1b
                };

                // Save the workbook as PDF using the configured options
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF successfully saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Output detailed error information
                Console.Error.WriteLine("An exception occurred while converting the workbook to PDF:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}