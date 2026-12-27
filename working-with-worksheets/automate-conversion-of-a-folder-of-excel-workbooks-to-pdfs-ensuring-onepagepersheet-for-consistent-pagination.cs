using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ExcelToPdfBatchConverter
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Usage:
        ///   ExcelToPdfBatchConverter.exe <inputFolder> <outputFolder>
        /// If arguments are omitted, the program uses the current directory for input
        /// and creates an "PdfOutput" subfolder for the results.
        /// </summary>
        static void Main(string[] args)
        {
            // Determine input and output folders
            string inputFolder;
            string outputFolder;

            if (args.Length >= 2)
            {
                inputFolder = args[0];
                outputFolder = args[1];
            }
            else
            {
                inputFolder = Directory.GetCurrentDirectory();
                outputFolder = Path.Combine(inputFolder, "PdfOutput");
                Console.WriteLine("No command‑line arguments supplied. Using defaults:");
                Console.WriteLine($"  Input folder : {inputFolder}");
                Console.WriteLine($"  Output folder: {outputFolder}");
            }

            // Validate input folder
            if (!Directory.Exists(inputFolder))
            {
                Console.Error.WriteLine($"Error: Input folder does not exist: {inputFolder}");
                return;
            }

            // Ensure output folder exists
            try
            {
                Directory.CreateDirectory(outputFolder);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: Could not create output folder '{outputFolder}'. {ex.Message}");
                return;
            }

            // Supported Excel extensions
            string[] extensions = new[] { ".xls", ".xlsx", ".xlsm", ".xlsb", ".csv", ".ods" };

            // Get all files recursively
            string[] files;
            try
            {
                files = Directory.GetFiles(inputFolder, "*.*", SearchOption.AllDirectories);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error while enumerating files in '{inputFolder}'. {ex.Message}");
                return;
            }

            int processedCount = 0;
            int errorCount = 0;

            foreach (string filePath in files)
            {
                string ext = Path.GetExtension(filePath);
                // Case‑insensitive check for supported extensions
                if (Array.FindIndex(extensions, e => e.Equals(ext, StringComparison.OrdinalIgnoreCase)) < 0)
                {
                    // Skip non‑Excel files
                    continue;
                }

                // Verify the source file actually exists (prevents FileNotFoundException)
                if (!File.Exists(filePath))
                {
                    Console.Error.WriteLine($"Source file not found: {filePath}");
                    errorCount++;
                    continue;
                }

                string relativePath = Path.GetRelativePath(inputFolder, filePath);
                string outputPdfPath = Path.Combine(outputFolder,
                    Path.ChangeExtension(relativePath, ".pdf"));

                // Ensure the directory for the output PDF exists
                try
                {
                    string? outputDir = Path.GetDirectoryName(outputPdfPath);
                    if (!string.IsNullOrEmpty(outputDir))
                    {
                        Directory.CreateDirectory(outputDir);
                    }
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Failed to create directory for '{outputPdfPath}'. {ex.Message}");
                    errorCount++;
                    continue;
                }

                try
                {
                    // Load the workbook
                    Workbook workbook = new Workbook(filePath);

                    // Prepare PDF save options
                    PdfSaveOptions pdfOptions = new PdfSaveOptions
                    {
                        // OnePagePerSheet forces each worksheet to be rendered on a single PDF page
                        OnePagePerSheet = true
                    };

                    // Save as PDF
                    workbook.Save(outputPdfPath, pdfOptions);

                    Console.WriteLine($"Converted: {relativePath} -> {Path.GetRelativePath(outputFolder, outputPdfPath)}");
                    processedCount++;
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Failed to convert '{relativePath}'. {ex.Message}");
                    errorCount++;
                }
            }

            Console.WriteLine();
            Console.WriteLine($"Processing complete. Successfully converted: {processedCount}, Errors: {errorCount}");
        }
    }
}