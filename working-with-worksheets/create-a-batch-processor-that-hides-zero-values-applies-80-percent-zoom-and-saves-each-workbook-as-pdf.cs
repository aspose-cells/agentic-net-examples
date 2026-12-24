using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace BatchPdfProcessor
{
    class Program
    {
        static void Main(string[] args)
        {
            // Expect two arguments: input folder and output folder
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: BatchPdfProcessor <input_folder> <output_folder>");
                return;
            }

            string inputFolder = args[0];
            string outputFolder = args[1];

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Input folder does not exist: {inputFolder}");
                return;
            }

            if (!Directory.Exists(outputFolder))
            {
                try
                {
                    Directory.CreateDirectory(outputFolder);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create output folder: {outputFolder}");
                    Console.WriteLine(ex.Message);
                    return;
                }
            }

            // Supported workbook extensions
            string[] extensions = new[] { ".xls", ".xlsx", ".xlsm", ".xlsb" };
            string[] files = Directory.GetFiles(inputFolder, "*.*", SearchOption.TopDirectoryOnly);
            int processedCount = 0;

            foreach (string filePath in files)
            {
                if (Array.IndexOf(extensions, Path.GetExtension(filePath).ToLowerInvariant()) < 0)
                    continue; // skip non‑workbook files

                if (!File.Exists(filePath))
                {
                    Console.WriteLine($"File not found (skipped): {filePath}");
                    continue;
                }

                try
                {
                    Console.WriteLine($"Processing: {Path.GetFileName(filePath)}");

                    // Load the workbook
                    Workbook workbook = new Workbook(filePath);

                    // Hide zero values globally if the API is available.
                    // In newer versions this property may be removed; the line is kept for compatibility.
                    // workbook.Settings.ShowZeroValues = false;

                    // Apply zoom to each worksheet (80%)
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        sheet.Zoom = 80;
                    }

                    // Prepare PDF output path
                    string pdfFileName = Path.GetFileNameWithoutExtension(filePath) + ".pdf";
                    string pdfPath = Path.Combine(outputFolder, pdfFileName);

                    // Save as PDF with default options
                    PdfSaveOptions pdfOptions = new PdfSaveOptions();
                    workbook.Save(pdfPath, pdfOptions);

                    Console.WriteLine($"Saved PDF: {pdfFileName}");
                    processedCount++;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing file '{filePath}': {ex.Message}");
                }
            }

            Console.WriteLine($"Batch processing completed. {processedCount} workbook(s) converted to PDF.");
        }
    }
}