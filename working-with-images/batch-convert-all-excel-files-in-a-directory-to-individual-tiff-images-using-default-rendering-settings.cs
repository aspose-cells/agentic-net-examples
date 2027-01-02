using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace ExcelToTiffBatchConverter
{
    class Program
    {
        /// <summary>
        /// Batch converts all Excel files in a directory to individual TIFF images using default rendering settings.
        /// Usage: ExcelToTiffBatchConverter.exe [inputDirectory] [outputDirectory]
        /// If no arguments are supplied, it defaults to "Input" and "Output" folders relative to the executable.
        /// </summary>
        static void Main(string[] args)
        {
            // Determine input and output directories
            string inputDir = args.Length > 0 ? args[0] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Input");
            string outputDir = args.Length > 1 ? args[1] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Output");

            // Validate input directory
            if (!Directory.Exists(inputDir))
            {
                Console.Error.WriteLine($"Input directory does not exist: {inputDir}");
                return;
            }

            // Ensure output directory exists
            Directory.CreateDirectory(outputDir);

            // Get all Excel files (xls, xlsx, xlsm, xlsb) in the input directory (non‑recursive)
            string[] excelFiles = Directory.GetFiles(inputDir, "*.*", SearchOption.TopDirectoryOnly);
            string[] supportedExtensions = new[] { ".xls", ".xlsx", ".xlsm", ".xlsb" };

            int processedCount = 0;
            foreach (string filePath in excelFiles)
            {
                if (Array.IndexOf(supportedExtensions, Path.GetExtension(filePath).ToLowerInvariant()) < 0)
                    continue; // Skip non‑Excel files

                try
                {
                    // Load the workbook
                    Workbook workbook = new Workbook(filePath);

                    // Set up image options for TIFF with default settings
                    ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                    {
                        ImageType = ImageType.Tiff // Default compression, resolution, etc.
                    };

                    // Create a renderer for the whole workbook
                    WorkbookRender renderer = new WorkbookRender(workbook, imgOptions);

                    // Build output file name (same base name, .tiff extension)
                    string outputFileName = Path.GetFileNameWithoutExtension(filePath) + ".tiff";
                    string outputPath = Path.Combine(outputDir, outputFileName);

                    // Render the entire workbook to a single multi‑page TIFF file
                    renderer.ToImage(outputPath);

                    Console.WriteLine($"Successfully converted: \"{Path.GetFileName(filePath)}\" → \"{outputFileName}\"");
                    processedCount++;
                }
                catch (Exception ex)
                {
                    // Do not hide failures – report them clearly
                    Console.Error.WriteLine($"Error converting \"{Path.GetFileName(filePath)}\": {ex.Message}");
                }
            }

            Console.WriteLine($"Processing complete. {processedCount} file(s) converted.");
        }
    }
}