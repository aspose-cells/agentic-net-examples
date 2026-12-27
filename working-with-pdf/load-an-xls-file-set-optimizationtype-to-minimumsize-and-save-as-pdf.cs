using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfOptimization
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file names.
            // Ensure that the input XLS file exists in the same directory as the executable
            // or provide a full path to the file.
            string inputPath = "input.xls";
            string outputPath = "output.pdf";

            // Verify that the input file exists.
            if (!System.IO.File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: The input file \"{inputPath}\" was not found.");
                return;
            }

            try
            {
                // Load the XLS workbook.
                Workbook workbook = new Workbook(inputPath);

                // Create PDF save options and set the optimization type to MinimumSize.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OptimizationType = PdfOptimizationType.MinimumSize
                };

                // Save the workbook as a PDF using the specified options.
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Successfully saved PDF to \"{outputPath}\" with OptimizationType = MinimumSize.");
            }
            catch (Exception ex)
            {
                // Output any exception details to the console.
                Console.Error.WriteLine("An error occurred while converting the XLS file to PDF:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}