using System;
using System.IO;
using Aspose.Cells;

namespace SetManualCalculationMode
{
    class Program
    {
        /// <summary>
        /// Entry point of the utility.
        /// Usage: SetManualCalculationMode.exe <inputFilePath> [outputFilePath]
        /// If outputFilePath is omitted, the input file will be overwritten.
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length == 0)
                {
                    Console.WriteLine("Error: No input file specified.");
                    Console.WriteLine("Usage: SetManualCalculationMode.exe <inputFilePath> [outputFilePath]");
                    return;
                }

                string inputPath = args[0];
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Determine output path
                string outputPath;
                if (args.Length >= 2 && !string.IsNullOrWhiteSpace(args[1]))
                {
                    outputPath = args[1];
                }
                else
                {
                    // Overwrite the original file
                    outputPath = inputPath;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook \"{inputPath}\" with {workbook.Worksheets.Count} worksheet(s).");

                // Iterate through all worksheets (for demonstration / logging)
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    Worksheet sheet = workbook.Worksheets[i];
                    Console.WriteLine($"Processing worksheet [{i}] \"{sheet.Name}\".");
                    // No per‑worksheet calculation mode exists; the setting is workbook‑wide.
                }

                // Set calculation mode to Manual for the entire workbook
                workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Manual;
                Console.WriteLine("Workbook calculation mode set to Manual.");

                // Save the workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}