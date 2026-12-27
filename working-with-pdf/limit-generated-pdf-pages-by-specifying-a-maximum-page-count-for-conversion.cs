using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace LimitPdfPagesDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input Excel file path (adjust as needed)
            string inputPath = "input.xlsx";
            // Output PDF file path
            string outputPath = "output_limited.pdf";
            // Maximum number of PDF pages to generate
            int maxPages = 5;

            try
            {
                // Verify that the input file exists
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Create PDF save options and set the maximum page count
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Limit the number of pages in the resulting PDF
                    // The PdfSaveOptions class provides the PageCount property for this purpose
                    PageCount = maxPages
                };

                // Save the workbook as PDF with the specified options
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF successfully saved to \"{outputPath}\" with a maximum of {maxPages} pages.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during PDF conversion:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}