// Title: C# program to batch remove unused styles from XLSX workbooks larger than 5 MB using Aspose.Cells
// Common Searches: C# batch remove unused styles from Excel files larger than 5 MB with Aspose.Cells | How to skip small XLSX files when cleaning up styles using Aspose.Cells in .NET | Automate removal of unused cell styles for large workbooks using Aspose.Cells RemoveUnusedStyles | Process a folder of Excel files and apply RemoveUnusedStyles only to files over 5 MB in C# | Aspose.Cells example for conditional style cleanup based on workbook size
// Tags: Aspose.Cells RemoveUnusedStyles batch processing | conditional workbook size style cleanup .NET | large Excel file optimization Aspose.Cells | skip small XLSX files C# automation | folder-wide Excel style removal using Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace BatchProcessExcludeUnusedStyles
{
    // The C# utility accepts a folder path, creates a 'Processed' subdirectory, iterates over *.xlsx files, copies files ≤5 MB unchanged, and for files >5 MB loads each workbook with Aspose.Cells, calls RemoveUnusedStyles(), and saves the optimized workbook to the output folder while reporting processed, skipped, and error counts.
    class Program
    {
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            if (args.Length != 1)
            {
                Console.WriteLine("Usage: BatchProcessExcludeUnusedStyles <folderPath>");
                return;
            }

            string folderPath = args[0];

            if (!Directory.Exists(folderPath))
            {
                Console.WriteLine($"Error: The folder \"{folderPath}\" does not exist.");
                return;
            }

            // Create an output sub‑folder to keep original files untouched (optional)
            string outputFolder = Path.Combine(folderPath, "Processed");
            Directory.CreateDirectory(outputFolder);

            string[] xlsxFiles = Directory.GetFiles(folderPath, "*.xlsx", SearchOption.TopDirectoryOnly);
            if (xlsxFiles.Length == 0)
            {
                Console.WriteLine("No XLSX files found in the specified folder.");
                return;
            }

            const long sizeThreshold = 5L * 1024 * 1024; // 5 MB in bytes
            int processedCount = 0;
            int skippedCount = 0;
            int errorCount = 0;

            foreach (string filePath in xlsxFiles)
            {
                try
                {
                    FileInfo fi = new FileInfo(filePath);
                    Console.WriteLine($"Processing \"{fi.Name}\" ({fi.Length / 1024 / 1024} MB)...");

                    if (fi.Length <= sizeThreshold)
                    {
                        Console.WriteLine("  Size below threshold; skipping ExcludeUnusedStyles.");
                        // Copy unchanged file to output folder for consistency
                        string destCopy = Path.Combine(outputFolder, fi.Name);
                        File.Copy(filePath, destCopy, true);
                        skippedCount++;
                        continue;
                    }

                    // Load workbook
                    Workbook workbook = new Workbook(filePath);

                    // Remove unused styles
                    workbook.RemoveUnusedStyles();

                    // Save to output folder (overwrites if exists)
                    string destPath = Path.Combine(outputFolder, fi.Name);
                    workbook.Save(destPath, SaveFormat.Xlsx);

                    Console.WriteLine("  Unused styles removed and file saved.");
                    processedCount++;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"  Error processing \"{Path.GetFileName(filePath)}\": {ex.Message}");
                    errorCount++;
                }
            }

            Console.WriteLine();
            Console.WriteLine("Batch processing completed.");
            Console.WriteLine($"  Files processed (styles removed): {processedCount}");
            Console.WriteLine($"  Files skipped (size <= 5 MB): {skippedCount}");
            Console.WriteLine($"  Files with errors: {errorCount}");
        }
    }
}
