using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfExport
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Loads an Excel workbook, configures PDF export to embed fonts,
        /// and saves the result as a PDF file that is compatible across platforms.
        /// </summary>
        static void Main(string[] args)
        {
            // Determine input and output file paths.
            // If the user supplies arguments, use them; otherwise fall back to sample files.
            string inputPath;
            string outputPath;

            if (args.Length >= 1)
            {
                inputPath = args[0];
                outputPath = args.Length >= 2 ? args[1] : Path.ChangeExtension(inputPath, ".pdf");
            }
            else
            {
                // Use a simple in‑memory workbook if no file is provided.
                inputPath = null;
                outputPath = "SampleOutput.pdf";
            }

            try
            {
                Workbook workbook;

                if (!string.IsNullOrEmpty(inputPath))
                {
                    // Validate that the input file exists.
                    if (!File.Exists(inputPath))
                    {
                        Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                        return;
                    }

                    // Load the workbook from the specified file.
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Workbook loaded from \"{inputPath}\".");
                }
                else
                {
                    // Create a minimal workbook with some data for demonstration.
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "Demo";
                    ws.Cells["A1"].PutValue("Aspose.Cells PDF Export Demo");
                    ws.Cells["A2"].PutValue(DateTime.Now);
                    ws.Cells["A3"].PutValue(12345);
                    Console.WriteLine("Created an in‑memory workbook for demonstration.");
                }

                // Configure PDF save options.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Embed standard Windows TrueType fonts (ASCII range) to ensure the PDF renders correctly
                    // on machines that do not have the same fonts installed.
                    EmbedStandardWindowsFonts = true,

                    // Use PDF/A‑1b compliance for maximum cross‑platform compatibility.
                    // PDF/A is an ISO‑standardized version of PDF specialized for archiving.
                    Compliance = PdfCompliance.PdfA1b,

                    // Optional: one page per worksheet can improve readability for large workbooks.
                    OnePagePerSheet = true
                };

                // Save the workbook as PDF using the configured options.
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"PDF successfully saved to \"{outputPath}\" with embedded fonts.");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors without swallowing them.
                Console.Error.WriteLine("An error occurred during PDF export:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}