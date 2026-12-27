using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfOptimizationDemo
{
    class Program
    {
        /// <summary>
        /// Demonstrates how to save an Excel workbook to PDF with the optimization type set to MinimumSize
        /// while keeping the original column widths unchanged.
        /// </summary>
        static void Main(string[] args)
        {
            // Validate command‑line arguments.
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: AsposeCellsPdfOptimizationDemo <input_excel_file> <output_pdf_file>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Verify that the input file exists.
            if (!System.IO.File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified Excel file.
                Workbook workbook = new Workbook(inputPath);

                // -----------------------------------------------------------------
                // Configure PDF save options.
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions();

                // Set the optimization type to MinimumSize.
                // This makes the generated PDF file as small as possible,
                // sacrificing print quality in favor of file size.
                pdfOptions.OptimizationType = PdfOptimizationType.MinimumSize;

                // Preserve original column widths.
                // By default Aspose.Cells keeps the column widths when converting to PDF.
                // No additional property is required, but the comment is kept here
                // to make the intention explicit.
                // (If you ever need to force auto‑fit, you would use pdfOptions.OnePagePerSheet = true;
                // however we deliberately avoid that to keep column widths.)

                // Save the workbook as a PDF using the configured options.
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF successfully saved to \"{outputPath}\" with OptimizationType = MinimumSize.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while converting the workbook to PDF:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}