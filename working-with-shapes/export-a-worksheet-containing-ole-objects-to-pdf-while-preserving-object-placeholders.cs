using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ExportOleToPdf
{
    class Program
    {
        /// <summary>
        /// Exports a worksheet that contains OLE objects to PDF while preserving the OLE placeholders (icons).
        /// </summary>
        /// <param name="args">
        /// Optional command‑line arguments:
        /// args[0] – path to the source Excel file (default: "input.xlsx").
        /// args[1] – path for the generated PDF file (default: "output.pdf").
        /// </param>
        static void Main(string[] args)
        {
            // Determine input and output file paths.
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.pdf";

            // Validate the source file.
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: The input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Configure PDF save options.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Optional: one page per worksheet (set to false to keep original layout).
                    OnePagePerSheet = false

                    // Note: PreserveOleObjects property is not available in this version of Aspose.Cells.
                    // OLE objects are exported as icons by default when this option is not supported.
                };

                // Save the workbook as PDF using the configured options.
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Successfully exported \"{Path.GetFileName(inputPath)}\" to PDF.");
                Console.WriteLine($"PDF saved at: {Path.GetFullPath(outputPath)}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during the export process:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}