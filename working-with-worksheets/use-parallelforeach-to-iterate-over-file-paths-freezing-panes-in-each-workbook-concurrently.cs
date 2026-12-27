using System;
using System.IO;
using System.Threading.Tasks;
using Aspose.Cells;

namespace FreezePanesParallel
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the folder containing the Excel files.
            // If a folder path is supplied as the first argument, use it; otherwise use the current directory.
            string inputFolder = args.Length > 0 ? args[0] : Directory.GetCurrentDirectory();

            if (!Directory.Exists(inputFolder))
            {
                Console.Error.WriteLine($"Input folder does not exist: {inputFolder}");
                return;
            }

            // Create an output folder to store the processed workbooks.
            string outputFolder = Path.Combine(inputFolder, "output");
            Directory.CreateDirectory(outputFolder);

            // Enumerate all .xlsx files in the input folder (non‑recursive).
            string[] excelFiles = Directory.GetFiles(inputFolder, "*.xlsx", SearchOption.TopDirectoryOnly);

            if (excelFiles.Length == 0)
            {
                Console.WriteLine($"No .xlsx files found in folder: {inputFolder}");
                return;
            }

            Console.WriteLine($"Found {excelFiles.Length} workbook(s). Starting parallel processing...");

            // Process each workbook in parallel.
            Parallel.ForEach(
                excelFiles,
                new ParallelOptions { MaxDegreeOfParallelism = Environment.ProcessorCount },
                filePath =>
                {
                    try
                    {
                        // Load the workbook.
                        using (Workbook workbook = new Workbook(filePath))
                        {
                            // Ensure there is at least one worksheet.
                            if (workbook.Worksheets.Count == 0)
                            {
                                Console.Error.WriteLine($"Workbook has no worksheets: {filePath}");
                                return;
                            }

                            // Freeze panes on the first worksheet at cell C3 with 3 frozen rows and 3 frozen columns.
                            Worksheet sheet = workbook.Worksheets[0];
                            sheet.FreezePanes("C3", 3, 3);

                            // Build the output file path (same name, placed in the output folder).
                            string outputPath = Path.Combine(outputFolder, Path.GetFileName(filePath));

                            // Save the modified workbook.
                            workbook.Save(outputPath, SaveFormat.Xlsx);

                            Console.WriteLine($"Processed: {Path.GetFileName(filePath)} -> {outputPath}");
                        }
                    }
                    catch (Exception ex)
                    {
                        // Report any errors; do not swallow them.
                        Console.Error.WriteLine($"Error processing '{filePath}': {ex.Message}");
                    }
                });

            Console.WriteLine("Parallel processing completed.");
        }
    }
}