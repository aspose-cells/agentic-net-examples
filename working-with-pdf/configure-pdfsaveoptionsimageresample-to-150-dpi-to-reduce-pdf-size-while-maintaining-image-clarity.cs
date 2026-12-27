using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsPdfResampleDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input Excel file and the output PDF file.
            string inputFile = "input.xlsx";
            string outputFile = "output.pdf";

            try
            {
                // Verify that the input file exists.
                if (!File.Exists(inputFile))
                {
                    Console.WriteLine($"Error: Input file \"{inputFile}\" does not exist.");
                    return;
                }

                // Load the workbook from the Excel file.
                Workbook workbook = new Workbook(inputFile);

                // Create PDF save options and set image resampling.
                PdfSaveOptions pdfOptions = new PdfSaveOptions();
                // Resample images to 150 DPI with 80% JPEG quality.
                pdfOptions.SetImageResample(150, 80);

                // Save the workbook as a PDF using the configured options.
                workbook.Save(outputFile, pdfOptions);

                Console.WriteLine($"PDF successfully saved to \"{outputFile}\" with image resampling set to 150 DPI.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during PDF conversion:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}