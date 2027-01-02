using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsBatchRecalc
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the directory containing the XLSX files.
            // If a path is supplied as a command‑line argument, use it; otherwise use the current directory.
            string folderPath = args.Length > 0 ? args[0] : Directory.GetCurrentDirectory();

            if (!Directory.Exists(folderPath))
            {
                Console.WriteLine($"Error: The directory \"{folderPath}\" does not exist.");
                return;
            }

            // Get all .xlsx files in the directory (non‑recursive).
            string[] xlsxFiles = Directory.GetFiles(folderPath, "*.xlsx", SearchOption.TopDirectoryOnly);

            if (xlsxFiles.Length == 0)
            {
                Console.WriteLine($"No XLSX files found in \"{folderPath}\".");
                return;
            }

            Console.WriteLine($"Found {xlsxFiles.Length} XLSX file(s) in \"{folderPath}\".");
            Console.WriteLine();

            foreach (string filePath in xlsxFiles)
            {
                try
                {
                    Console.WriteLine($"Processing \"{Path.GetFileName(filePath)}\"...");

                    // Load the workbook.
                    Workbook workbook = new Workbook(filePath);

                    // Set calculation mode to Automatic.
                    workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Automatic;

                    // Recalculate all formulas.
                    workbook.CalculateFormula();

                    // Overwrite the original file with the recalculated workbook.
                    workbook.Save(filePath, SaveFormat.Xlsx);

                    Console.WriteLine("  -> Recalculated and saved successfully.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"  -> Failed: {ex.Message}");
                }

                Console.WriteLine();
            }

            Console.WriteLine("Processing completed.");
        }
    }
}