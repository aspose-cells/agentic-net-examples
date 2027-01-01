using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfExport
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Usage: AsposeCellsPdfExport.exe <input_excel_path> <output_pdf_path>
        /// The program loads the specified Excel workbook, configures PDF export options to
        /// place each worksheet on a single page and fit all columns onto that page, then saves
        /// the result as a PDF file.
        /// </summary>
        static void Main(string[] args)
        {
            // Validate command‑line arguments.
            if (args == null || args.Length < 2)
            {
                Console.WriteLine("Incorrect usage.");
                Console.WriteLine("Usage: AsposeCellsPdfExport.exe <input_excel_path> <output_pdf_path>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified Excel file.
                Workbook workbook = new Workbook(inputPath);

                // Configure PDF save options.
                // PdfSaveOptions derives from ImageOrPrintOptions, so the properties are available directly.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Ensure each worksheet is rendered on a single page.
                    OnePagePerSheet = true,

                    // Fit all columns of the worksheet onto that single page.
                    AllColumnsInOnePagePerSheet = true,

                    // Optional: keep the default PDF compliance (PDF/A not required here).
                    // Compliance = PdfCompliance.PdfA1b,

                    // Optional: set a title for the PDF document.
                    // Title = "Exported Workbook"
                };

                // Save the workbook as a PDF using the configured options.
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF successfully saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Catch any exception thrown by Aspose.Cells or the .NET runtime and report it.
                Console.WriteLine("An error occurred during PDF conversion:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}