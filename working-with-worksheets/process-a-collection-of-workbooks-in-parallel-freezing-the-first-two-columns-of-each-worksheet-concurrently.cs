using System;
using System.IO;
using System.Collections.Generic;
using System.Threading.Tasks;
using Aspose.Cells;

namespace FreezeFirstTwoColumnsParallel
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output directories.
            // If arguments are provided, use them; otherwise default to subfolders.
            string inputDir = args.Length > 0 ? args[0] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "InputWorkbooks");
            string outputDir = args.Length > 1 ? args[1] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "OutputWorkbooks");

            if (!Directory.Exists(inputDir))
            {
                Console.Error.WriteLine($"Input directory does not exist: {inputDir}");
                return;
            }

            // Ensure output directory exists.
            Directory.CreateDirectory(outputDir);

            // Gather all workbook files (support common Excel extensions).
            string[] extensions = new[] { ".xlsx", ".xls", ".xlsm", ".xlsb", ".csv", ".ods" };
            List<string> workbookFiles = new List<string>();
            foreach (var ext in extensions)
            {
                workbookFiles.AddRange(Directory.GetFiles(inputDir, "*" + ext, SearchOption.TopDirectoryOnly));
            }

            if (workbookFiles.Count == 0)
            {
                Console.WriteLine("No workbook files found to process.");
                return;
            }

            Console.WriteLine($"Found {workbookFiles.Count} workbook(s). Starting parallel processing...");

            // Parallel processing of each workbook.
            ParallelOptions parallelOptions = new ParallelOptions
            {
                // Use as many threads as there are logical processors.
                MaxDegreeOfParallelism = Environment.ProcessorCount
            };

            Parallel.ForEach(workbookFiles, parallelOptions, workbookPath =>
            {
                string fileName = Path.GetFileName(workbookPath);
                try
                {
                    // Load the workbook.
                    Workbook workbook = new Workbook(workbookPath);

                    // Iterate through all worksheets.
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        // Freeze the first two columns.
                        // Using the overload that takes row, column, freezedRows, freezedColumns.
                        // Row index = 0 (no frozen rows), column index = 2 (C column), freezedRows = 0, freezedColumns = 2.
                        sheet.FreezePanes(0, 2, 0, 2);
                    }

                    // Save the modified workbook to the output directory, preserving format.
                    string outputPath = Path.Combine(outputDir, fileName);
                    workbook.Save(outputPath);
                    Console.WriteLine($"Processed and saved: {fileName}");
                }
                catch (Exception ex)
                {
                    // Log the error but continue processing other files.
                    Console.Error.WriteLine($"Error processing '{fileName}': {ex.Message}");
                }
            });

            Console.WriteLine("Processing completed.");
        }
    }
}