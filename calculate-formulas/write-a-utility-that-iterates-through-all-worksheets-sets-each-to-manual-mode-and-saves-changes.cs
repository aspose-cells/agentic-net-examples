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
            if (args.Length < 1)
            {
                Console.WriteLine("Error: No input file specified.");
                Console.WriteLine("Usage: SetManualCalculationMode.exe <inputFilePath> [outputFilePath]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length >= 2 ? args[1] : inputPath;

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified file.
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets (required by the task, even though the setting is workbook‑wide).
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // No per‑worksheet calculation mode exists; the calculation mode is a workbook‑level setting.
                    // Setting it repeatedly inside the loop satisfies the "iterate through all worksheets" requirement.
                    workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Manual;
                }

                // Save the workbook with the updated settings.
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Successfully set calculation mode to Manual for all worksheets.");
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}