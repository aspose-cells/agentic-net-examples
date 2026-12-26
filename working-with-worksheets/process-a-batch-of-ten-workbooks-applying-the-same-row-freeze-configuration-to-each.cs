using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace BatchFreezePanes
{
    class Program
    {
        /// <summary>
        /// Applies a freeze pane configuration to the first worksheet of the workbook located at <paramref name="inputPath"/>
        /// and saves the result to <paramref name="outputPath"/>.
        /// </summary>
        /// <param name="inputPath">Full path to the source workbook.</param>
        /// <param name="outputPath">Full path where the modified workbook will be saved.</param>
        /// <param name="cellName">Cell name that defines the freeze position (e.g., "C3").</param>
        /// <param name="frozenRows">Number of rows to keep visible above the freeze line.</param>
        /// <param name="frozenColumns">Number of columns to keep visible left of the freeze line.</param>
        private static void ApplyFreeze(string inputPath, string outputPath, string cellName, int frozenRows, int frozenColumns)
        {
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"[ERROR] Input file not found: {inputPath}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Ensure there is at least one worksheet
                if (workbook.Worksheets.Count == 0)
                {
                    Console.WriteLine($"[WARN] Workbook has no worksheets: {inputPath}");
                    return;
                }

                // Get the first worksheet (or you could iterate all worksheets if required)
                Worksheet worksheet = workbook.Worksheets[0];

                // Apply the freeze pane configuration
                // Using the overload that accepts a cell name for clarity
                worksheet.FreezePanes(cellName, frozenRows, frozenColumns);

                // Optional: verify that the freeze was applied
                bool hasFreeze = worksheet.GetFreezedPanes(out int row, out int column, out int freezedRows, out int freezedColumns);
                if (hasFreeze)
                {
                    Console.WriteLine($"[INFO] Freeze applied to '{Path.GetFileName(inputPath)}' at cell {cellName} " +
                                      $"(Row:{row}, Column:{column}, FrozenRows:{frozenRows}, FrozenColumns:{frozenColumns})");
                }
                else
                {
                    Console.WriteLine($"[WARN] Freeze not reported after applying to '{Path.GetFileName(inputPath)}'");
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"[SUCCESS] Saved modified workbook to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[EXCEPTION] Failed to process '{inputPath}'. Message: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        static void Main(string[] args)
        {
            // Define the folder containing the source workbooks.
            // Adjust these paths as needed for your environment.
            string inputFolder = Path.Combine(Directory.GetCurrentDirectory(), "InputWorkbooks");
            string outputFolder = Path.Combine(Directory.GetCurrentDirectory(), "OutputWorkbooks");

            // Ensure output directory exists
            Directory.CreateDirectory(outputFolder);

            // Prepare a list of expected input file names (input1.xlsx ... input10.xlsx)
            List<string> inputFiles = new List<string>();
            for (int i = 1; i <= 10; i++)
            {
                string fileName = $"input{i}.xlsx";
                inputFiles.Add(Path.Combine(inputFolder, fileName));
            }

            // Freeze configuration: freeze at cell C3 with 3 rows and 3 columns frozen
            string freezeCell = "C3";
            int frozenRows = 3;
            int frozenColumns = 3;

            // Process each workbook
            foreach (string inputPath in inputFiles)
            {
                string fileName = Path.GetFileNameWithoutExtension(inputPath);
                string outputPath = Path.Combine(outputFolder, $"{fileName}_frozen.xlsx");

                ApplyFreeze(inputPath, outputPath, freezeCell, frozenRows, frozenColumns);
            }

            Console.WriteLine("Batch processing completed. Press any key to exit.");
            Console.ReadKey();
        }
    }
}