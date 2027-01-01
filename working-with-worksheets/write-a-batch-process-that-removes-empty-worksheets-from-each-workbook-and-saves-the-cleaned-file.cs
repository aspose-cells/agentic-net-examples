using System;
using System.IO;
using System.Linq;
using Aspose.Cells;

namespace RemoveEmptyWorksheetsBatch
{
    class Program
    {
        /// <summary>
        /// Determines whether the specified worksheet contains any data.
        /// </summary>
        /// <param name="worksheet">The worksheet to evaluate.</param>
        /// <returns>True if the worksheet is empty; otherwise, false.</returns>
        private static bool IsWorksheetEmpty(Worksheet worksheet)
        {
            // MaxDataRow and MaxDataColumn return -1 when there is no data.
            return worksheet.Cells.MaxDataRow < 0 && worksheet.Cells.MaxDataColumn < 0;
        }

        static void Main(string[] args)
        {
            // Expect two arguments: input folder and output folder.
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: RemoveEmptyWorksheetsBatch <input_folder> <output_folder>");
                return;
            }

            string inputFolder = args[0];
            string outputFolder = args[1];

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Error: Input folder does not exist: {inputFolder}");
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
                    Console.WriteLine($"Error: Could not create output folder '{outputFolder}'. {ex.Message}");
                    return;
                }
            }

            // Supported Excel extensions.
            string[] extensions = new[] { ".xls", ".xlsx", ".xlsm", ".xlsb", ".csv" };

            string[] files = Directory.GetFiles(inputFolder);
            int processedCount = 0;
            int errorCount = 0;

            foreach (string filePath in files)
            {
                string ext = Path.GetExtension(filePath);
                // Skip files that are not in the supported extensions list (case‑insensitive).
                if (!extensions.Any(e => e.Equals(ext, StringComparison.OrdinalIgnoreCase)))
                {
                    continue;
                }

                // Ensure the source file actually exists before attempting to load it.
                if (!File.Exists(filePath))
                {
                    Console.WriteLine($"Warning: File not found '{filePath}'. Skipping.");
                    continue;
                }

                try
                {
                    using (Workbook workbook = new Workbook(filePath))
                    {
                        bool anyRemoved = false;
                        // Iterate backwards so removal does not affect the index order.
                        for (int i = workbook.Worksheets.Count - 1; i >= 0; i--)
                        {
                            Worksheet ws = workbook.Worksheets[i];
                            if (IsWorksheetEmpty(ws))
                            {
                                Console.WriteLine($"Removing empty worksheet '{ws.Name}' from file '{Path.GetFileName(filePath)}'.");
                                workbook.Worksheets.RemoveAt(i);
                                anyRemoved = true;
                            }
                        }

                        // Save the cleaned workbook (preserves original if nothing was removed).
                        string outputPath = Path.Combine(outputFolder, Path.GetFileName(filePath));
                        workbook.Save(outputPath);
                        Console.WriteLine($"Saved cleaned workbook to '{outputPath}'.{(anyRemoved ? " (empty sheets removed)" : "")}");
                    }

                    processedCount++;
                }
                catch (Exception ex)
                {
                    errorCount++;
                    Console.WriteLine($"Error processing file '{filePath}': {ex.Message}");
                }
            }

            Console.WriteLine($"Batch processing completed. Files processed: {processedCount}, Errors: {errorCount}.");
        }
    }
}