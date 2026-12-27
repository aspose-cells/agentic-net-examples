using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsStandardSizePdf
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input Excel file
            string inputPath = "input.xlsx";

            // Path to the output PDF file
            string outputPath = "output.pdf";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file '{inputPath}' does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the input file
                Workbook workbook = new Workbook(inputPath);

                // Create PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Apply Standard optimization (high print quality) to reduce PDF size while preserving layout
                    OptimizationType = PdfOptimizationType.Standard,

                    // Keep one page per worksheet to avoid merging sheets,
                    // which can affect column width rendering.
                    OnePagePerSheet = true
                };

                // Save the workbook as PDF using the configured options
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF successfully saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while converting the workbook to PDF:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}