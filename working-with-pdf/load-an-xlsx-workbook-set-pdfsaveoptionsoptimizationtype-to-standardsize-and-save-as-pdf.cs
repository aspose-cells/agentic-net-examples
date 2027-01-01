using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfOptimizationDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.pdf";

            try
            {
                // Load the XLSX workbook
                Workbook workbook = new Workbook(inputPath);

                // Create PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions();

                // Set the optimization type to Standard (high print quality)
                pdfOptions.OptimizationType = PdfOptimizationType.Standard;

                // Save the workbook as PDF with the specified options
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Workbook successfully saved as PDF to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while converting the workbook to PDF:");
                Console.Error.WriteLine(ex.Message);
            }
        }
    }
}