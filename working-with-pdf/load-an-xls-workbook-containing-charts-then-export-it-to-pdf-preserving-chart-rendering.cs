using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsChartToPdf
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Usage:
        ///   AsposeCellsChartToPdf.exe [inputXlsPath] [outputPdfPath]
        /// If no arguments are supplied, defaults to "input.xls" and "output.pdf" in the executable's directory.
        /// </summary>
        static void Main(string[] args)
        {
            // Resolve input and output file paths
            string inputPath = args.Length > 0 ? args[0] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "input.xls");
            string outputPath = args.Length > 1 ? args[1] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "output.pdf");

            Console.WriteLine($"Input XLS file : {inputPath}");
            Console.WriteLine($"Output PDF file: {outputPath}");

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: The input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook (charts are loaded automatically)
                Workbook workbook = new Workbook(inputPath);

                // Configure PDF save options to ensure charts are rendered correctly
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Render each worksheet on its own page(s) – change as needed
                    OnePagePerSheet = false,

                    // Use PDF/A-1b compliance (optional, can be omitted)
                    Compliance = PdfCompliance.PdfA1b,

                    // Refresh chart cache so the latest data is used when rendering
                    RefreshChartCache = true
                };

                // Save the workbook as PDF with the specified options
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine("Conversion completed successfully.");
            }
            catch (Exception ex)
            {
                // Output full exception details for troubleshooting
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.ToString());
            }
        }
    }
}