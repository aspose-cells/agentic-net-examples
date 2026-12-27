using System;
using System.IO;
using System.Linq;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace BatchTableToRangeToOds
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output directories.
            // If arguments are provided, use them; otherwise default to "Input" and "Output" folders
            string inputDir = args.Length > 0 ? args[0] : Path.Combine(Directory.GetCurrentDirectory(), "Input");
            string outputDir = args.Length > 1 ? args[1] : Path.Combine(Directory.GetCurrentDirectory(), "Output");

            Console.WriteLine($"Input directory: {inputDir}");
            Console.WriteLine($"Output directory: {outputDir}");

            // Validate directories
            if (!Directory.Exists(inputDir))
            {
                Console.Error.WriteLine($"Error: Input directory does not exist: {inputDir}");
                return;
            }

            if (!Directory.Exists(outputDir))
            {
                try
                {
                    Directory.CreateDirectory(outputDir);
                    Console.WriteLine($"Created output directory: {outputDir}");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Failed to create output directory: {ex.Message}");
                    return;
                }
            }

            // Supported workbook extensions
            string[] supportedExtensions = new[] { ".xlsx", ".xls", ".xlsm", ".ods", ".csv" };

            // Get all workbook files in the input directory (non‑recursive)
            string[] workbookFiles = Directory.GetFiles(inputDir);
            int processedCount = 0;

            foreach (string filePath in workbookFiles)
            {
                string ext = Path.GetExtension(filePath);
                if (!supportedExtensions.Any(e => e.Equals(ext, StringComparison.OrdinalIgnoreCase)))
                {
                    // Skip unsupported files
                    continue;
                }

                Console.WriteLine($"\nProcessing file: {Path.GetFileName(filePath)}");

                // Ensure the file actually exists before attempting to load
                if (!File.Exists(filePath))
                {
                    Console.Error.WriteLine($"File not found: {filePath}");
                    continue;
                }

                try
                {
                    // Load the workbook
                    Workbook workbook = new Workbook(filePath);

                    // Iterate through each worksheet
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        // ListObjects represent tables in a worksheet
                        ListObjectCollection tables = sheet.ListObjects;

                        // Convert each table to a normal range (iterate backwards because collection changes)
                        for (int i = tables.Count - 1; i >= 0; i--)
                        {
                            ListObject table = tables[i];
                            table.ConvertToRange();

                            // Use DisplayName as the table identifier (Name property may not be available in some versions)
                            string tableName = table.DisplayName ?? string.Empty;

                            Console.WriteLine($"  - Converted table \"{tableName}\" in sheet \"{sheet.Name}\" to range.");
                        }
                    }

                    // Build output file name with .ods extension
                    string outputFileName = Path.GetFileNameWithoutExtension(filePath) + ".ods";
                    string outputPath = Path.Combine(outputDir, outputFileName);

                    // Save as ODS
                    workbook.Save(outputPath, SaveFormat.Ods);
                    Console.WriteLine($"Saved ODS file: {outputFileName}");

                    processedCount++;
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Failed to process \"{Path.GetFileName(filePath)}\": {ex.Message}");
                }
            }

            Console.WriteLine($"\nBatch processing completed. Successfully processed {processedCount} file(s).");
        }
    }
}