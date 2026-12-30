using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfExportRetry
{
    class Program
    {
        /// <summary>
        /// Entry point of the console application.
        /// Expected arguments:
        ///   1. Input Excel file path (e.g., "input.xlsx")
        ///   2. Output PDF file path (e.g., "output.pdf")
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: AsposeCellsPdfExportRetry <inputExcelPath> <outputPdfPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                ExportPdfWithRetry(inputPath, outputPath);
                Console.WriteLine($"PDF export completed successfully: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"PDF export failed after retries. Exception: {ex.Message}");
            }
        }

        /// <summary>
        /// Attempts to export an Excel workbook to PDF.
        /// If the first attempt fails, it retries once after enabling
        /// ImageOrPrintOptions.OutputBlankPageWhenNothingToPrint.
        /// </summary>
        /// <param name="excelPath">Path to the source Excel file.</param>
        /// <param name="pdfPath">Desired output PDF file path.</param>
        private static void ExportPdfWithRetry(string excelPath, string pdfPath)
        {
            const int maxAttempts = 2;
            int attempt = 0;
            bool useBlankPageOption = false;

            while (attempt < maxAttempts)
            {
                attempt++;
                try
                {
                    using (Workbook workbook = new Workbook(excelPath))
                    {
                        // If this is a retry, configure ImageOrPrintOptions to output a blank page when nothing is printed.
                        if (useBlankPageOption)
                        {
                            ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                            {
                                OutputBlankPageWhenNothingToPrint = true,
                                OnePagePerSheet = true
                            };

                            // Render each worksheet to an image (discarded) to trigger the option.
                            for (int i = 0; i < workbook.Worksheets.Count; i++)
                            {
                                Worksheet sheet = workbook.Worksheets[i];
                                SheetRender renderer = new SheetRender(sheet, renderOptions);
                                using (MemoryStream ms = new MemoryStream())
                                {
                                    renderer.ToImage(0, ms);
                                }
                            }
                        }

                        // Save the workbook as PDF.
                        workbook.Save(pdfPath, SaveFormat.Pdf);
                    }

                    // Export succeeded; exit the loop.
                    break;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Attempt {attempt} failed: {ex.Message}");

                    if (attempt >= maxAttempts)
                    {
                        // No more retries left; rethrow the exception.
                        throw;
                    }

                    // Prepare for the retry: enable the blank‑page option.
                    useBlankPageOption = true;
                    Console.WriteLine("Retrying export with OutputBlankPageWhenNothingToPrint = true...");
                }
            }
        }
    }
}