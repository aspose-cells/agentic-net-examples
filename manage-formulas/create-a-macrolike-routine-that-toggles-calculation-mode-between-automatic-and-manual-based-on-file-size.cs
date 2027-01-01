// Title: C# program to toggle Aspose.Cells calculation mode (Automatic/Manual) based on Excel file size
// Common Searches: C# Aspose.Cells change calculation mode to manual for Excel files larger than 5 MB | How to set automatic calculation mode in Aspose.Cells when workbook size is under a threshold | Toggle formula calculation mode in .NET based on Excel file size using Aspose.Cells | Aspose.Cells example for switching calculation mode depending on workbook size | Set calculation mode to manual for large Excel workbooks with Aspose.Cells API
// Tags: Aspose.Cells conditional formula calculation mode | C# workbook size based calculation mode switch | manual calculation for large Excel workbook using Aspose | FormulaSettings.CalculationMode usage example | save workbook after calculation mode change

using System;
using System.IO;
using Aspose.Cells;

namespace ToggleCalculationMode
{
    // The C# console application reads an Excel file path, checks its size against a 5 MB threshold, loads the workbook with Aspose.Cells, compares the current FormulaSettings.CalculationMode, switches to Manual when the file exceeds the threshold or to Automatic otherwise, optionally recalculates formulas, and saves the modified workbook to a new file.
    class Program
    {
        // Threshold in bytes (e.g., 5 MB)
        private const long SizeThreshold = 5 * 1024 * 1024;

        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: ToggleCalculationMode <excel-file-path> [output-file-path]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1 ? args[1] : GetOutputPath(inputPath);

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: File not found - {inputPath}");
                return;
            }

            try
            {
                // Determine file size
                long fileSize = new FileInfo(inputPath).Length;
                Console.WriteLine($"File size: {fileSize} bytes");

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Current calculation mode
                CalcModeType currentMode = workbook.Settings.FormulaSettings.CalculationMode;
                Console.WriteLine($"Current Calculation Mode: {currentMode}");

                // Decide new mode based on size
                CalcModeType newMode = fileSize > SizeThreshold ? CalcModeType.Manual : CalcModeType.Automatic;

                if (currentMode != newMode)
                {
                    workbook.Settings.FormulaSettings.CalculationMode = newMode;
                    Console.WriteLine($"Calculation mode changed to: {newMode}");
                }
                else
                {
                    Console.WriteLine($"No change required. Calculation mode remains: {currentMode}");
                }

                // Optional: recalculate formulas if switched to Automatic
                if (newMode == CalcModeType.Automatic)
                {
                    workbook.CalculateFormula();
                    Console.WriteLine("Formulas recalculated.");
                }

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }

        private static string GetOutputPath(string inputPath)
        {
            string directory = Path.GetDirectoryName(inputPath) ?? Directory.GetCurrentDirectory();
            string filenameWithoutExt = Path.GetFileNameWithoutExtension(inputPath);
            string newFileName = $"{filenameWithoutExt}_Toggled.xlsx";
            return Path.Combine(directory, newFileName);
        }
    }
}
