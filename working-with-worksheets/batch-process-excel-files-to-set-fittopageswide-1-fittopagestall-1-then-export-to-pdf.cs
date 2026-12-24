using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace BatchExcelToPdf
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Usage: BatchExcelToPdf.exe [inputFolder] [outputFolder]
        /// If no arguments are supplied, it defaults to "Input" and "Output" folders
        /// located in the same directory as the executable.
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                // Determine input and output directories
                string baseDir = AppDomain.CurrentDomain.BaseDirectory;
                string inputFolder = args.Length > 0 ? args[0] : Path.Combine(baseDir, "Input");
                string outputFolder = args.Length > 1 ? args[1] : Path.Combine(baseDir, "Output");

                // Validate folders
                if (!Directory.Exists(inputFolder))
                {
                    Console.WriteLine($"Input folder does not exist: {inputFolder}");
                    return;
                }

                if (!Directory.Exists(outputFolder))
                {
                    Directory.CreateDirectory(outputFolder);
                    Console.WriteLine($"Created output folder: {outputFolder}");
                }

                // Get all Excel files (xlsx, xls, xlsm) in the input folder
                string[] excelFiles = Directory.GetFiles(inputFolder, "*.*", SearchOption.TopDirectoryOnly);
                if (excelFiles.Length == 0)
                {
                    Console.WriteLine("No Excel files found in the input folder.");
                    return;
                }

                foreach (string excelPath in excelFiles)
                {
                    string extension = Path.GetExtension(excelPath).ToLowerInvariant();
                    if (extension != ".xlsx" && extension != ".xls" && extension != ".xlsm")
                    {
                        // Skip non‑Excel files
                        continue;
                    }

                    string pdfFileName = Path.GetFileNameWithoutExtension(excelPath) + ".pdf";
                    string pdfPath = Path.Combine(outputFolder, pdfFileName);

                    try
                    {
                        ProcessWorkbook(excelPath, pdfPath);
                        Console.WriteLine($"Successfully processed: {Path.GetFileName(excelPath)} -> {pdfFileName}");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error processing '{excelPath}': {ex.Message}");
                    }
                }

                Console.WriteLine("Batch processing completed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Fatal error: {ex.Message}");
            }
        }

        /// <summary>
        /// Loads an Excel workbook, sets the page‑setup scaling to fit one page wide and tall,
        /// and saves the result as a PDF file.
        /// </summary>
        /// <param name="excelPath">Full path to the source Excel file.</param>
        /// <param name="pdfPath">Full path where the PDF should be saved.</param>
        private static void ProcessWorkbook(string excelPath, string pdfPath)
        {
            // Load the workbook from the specified file
            Workbook workbook = new Workbook(excelPath);

            // Apply FitToPagesWide = 1 and FitToPagesTall = 1 to every worksheet
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                sheet.PageSetup.FitToPagesWide = 1;
                sheet.PageSetup.FitToPagesTall = 1;
            }

            // Create PDF save options (optional – you can customize further if needed)
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Example: ensure each worksheet is rendered on a single PDF page
                OnePagePerSheet = true
            };

            // Save the workbook as PDF using the configured options
            workbook.Save(pdfPath, pdfOptions);
        }
    }
}