using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsXlsbToPdf
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            string inputPath = "input.xlsb";
            string outputPath = "output.pdf";

            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file '{inputPath}' not found.");
                return;
            }

            try
            {
                // Load the XLSB workbook with explicit format
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsb);
                Workbook workbook = new Workbook(inputPath, loadOptions);

                // Configure PDF save options (using only supported properties)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example of a supported option: render grid lines if needed
                    // RenderGridLines = true
                };

                // Save the workbook as PDF
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Successfully converted '{inputPath}' to PDF.");
                Console.WriteLine($"Output file: {outputPath}");
            }
            catch (Exception ex)
            {
                // Output detailed error information
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}