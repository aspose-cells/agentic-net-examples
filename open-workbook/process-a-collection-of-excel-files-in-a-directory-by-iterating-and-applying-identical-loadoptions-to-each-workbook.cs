// Title: How to batch‑load Excel workbooks from a folder with a common LoadOptions using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells load all .xlsx files in a directory with the same LoadOptions | process multiple Excel workbooks in a folder using Aspose.Cells and shared memory‑preference settings | batch open Excel files with Aspose.Cells .NET applying common LoadOptions and recalculate formulas | Aspose.Cells iterate over Excel files in a folder and save processed workbooks to a subdirectory | how to use LoadOptions.MemorySetting.MemoryPreference for batch processing of large Excel workbooks in C#
// Tags: batch load Excel workbooks Aspose.Cells | shared LoadOptions C# | memory‑preference LoadOptions Aspose.Cells | process Excel files in directory Aspose.Cells | save processed workbooks to subfolder C#

using System;
using System.IO;
using System.Linq;
using Aspose.Cells;

namespace AsposeCellsBatchProcessor
{
    // Scans a specified folder, filters .xls/.xlsx/.xlsm/.xlsb files, loads each workbook with a single LoadOptions instance (MemoryPreference), recalculates formulas, and saves the modified workbook to a "Processed" subdirectory while logging progress and handling errors individually.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length != 1)
            {
                Console.WriteLine("Usage: AsposeCellsBatchProcessor <directoryPath>");
                return;
            }

            string directoryPath = args[0];

            if (!Directory.Exists(directoryPath))
            {
                Console.WriteLine($"Error: The directory \"{directoryPath}\" does not exist.");
                return;
            }

            // Define the file extensions we consider as Excel workbooks
            string[] excelExtensions = new[] { ".xls", ".xlsx", ".xlsm", ".xlsb" };

            // Prepare a common LoadOptions instance that will be used for every workbook
            LoadOptions commonLoadOptions = CreateCommonLoadOptions();

            // Enumerate files
            string[] files = Directory.GetFiles(directoryPath);
            int processedCount = 0;

            foreach (string filePath in files)
            {
                string extension = Path.GetExtension(filePath);
                // Skip files whose extensions are not in the allowed list (case‑insensitive)
                if (!excelExtensions.Contains(extension, StringComparer.OrdinalIgnoreCase))
                {
                    continue;
                }

                // Ensure the file still exists before attempting to load
                if (!File.Exists(filePath))
                {
                    Console.WriteLine($"Warning: File \"{filePath}\" was not found.");
                    continue;
                }

                try
                {
                    // Load the workbook with the shared LoadOptions
                    using (Workbook workbook = new Workbook(filePath, commonLoadOptions))
                    {
                        // Output basic information
                        Console.WriteLine($"Loaded \"{Path.GetFileName(filePath)}\" successfully.");
                        Console.WriteLine($"  Worksheets count: {workbook.Worksheets.Count}");
                        Console.WriteLine($"  File format: {workbook.FileFormat}");

                        // Recalculate formulas (optional processing)
                        workbook.CalculateFormula();

                        // Save the processed workbook to a subfolder "Processed"
                        string processedDir = Path.Combine(directoryPath, "Processed");
                        Directory.CreateDirectory(processedDir);
                        string outputPath = Path.Combine(processedDir, Path.GetFileName(filePath));
                        workbook.Save(outputPath);
                        Console.WriteLine($"  Saved processed workbook to \"{outputPath}\".");
                    }

                    processedCount++;
                }
                catch (Exception ex)
                {
                    // Report any errors without stopping the whole batch
                    Console.WriteLine($"Error processing \"{Path.GetFileName(filePath)}\": {ex.Message}");
                }
            }

            Console.WriteLine($"Processing completed. Total workbooks processed: {processedCount}");
        }

        private static LoadOptions CreateCommonLoadOptions()
        {
            // Default constructor creates a LoadOptions with default settings.
            LoadOptions options = new LoadOptions();

            // Prefer memory usage over performance (useful for large files).
            options.MemorySetting = MemorySetting.MemoryPreference;

            // Additional settings (e.g., password) can be configured here if required.
            // options.Password = "yourPassword";

            return options;
        }
    }
}
