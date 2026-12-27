using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsChartFreePdf
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Usage: AsposeCellsChartFreePdf.exe [inputWorkbookPath] [outputPdfPath]
        /// If arguments are omitted, defaults "input.xlsx" and "output.pdf" are used.
        /// </summary>
        static void Main(string[] args)
        {
            // Resolve input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.pdf";

            // Verify that the input workbook exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input workbook not found at \"{inputPath}\".");
                return;
            }

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(inputPath);

                // ------------------------------------------------------------
                // Remove all charts from every worksheet (chart‑free requirement)
                // ------------------------------------------------------------
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Charts collection must be iterated backwards when removing items
                    for (int i = sheet.Charts.Count - 1; i >= 0; i--)
                    {
                        sheet.Charts.RemoveAt(i);
                    }
                }

                // ------------------------------------------------------------
                // Configure PDF save options to preserve original cell formatting
                // ------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Preserve the layout as it appears in Excel
                    OnePagePerSheet = false,

                    // Example: enforce PDF/A‑1b compliance (optional, can be omitted)
                    // Compliance = PdfCompliance.PdfA1b,

                    // Keep the default font embedding behavior (true) to retain appearance
                    // EmbedStandardWindowsFonts = true
                };

                // Save the chart‑free workbook as a PDF document
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Success: Workbook saved to PDF at \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}