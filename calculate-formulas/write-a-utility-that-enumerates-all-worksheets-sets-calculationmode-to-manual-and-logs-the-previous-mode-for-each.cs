using System;
using Aspose.Cells;

namespace WorksheetCalculationModeUtility
{
    class Program
    {
        /// <summary>
        /// Entry point of the utility.
        /// Usage: WorksheetCalculationModeUtility.exe <input.xlsx> <output.xlsx>
        /// </summary>
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 2)
            {
                Console.WriteLine("Incorrect number of arguments.");
                Console.WriteLine("Usage: WorksheetCalculationModeUtility.exe <input.xlsx> <output.xlsx>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Verify that the input file exists
            if (!System.IO.File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Capture the current calculation mode (it is a workbook‑wide setting)
                CalcModeType previousMode = workbook.Settings.FormulaSettings.CalculationMode;

                // Enumerate all worksheets and log the previous mode for each
                Console.WriteLine("Logging previous CalculationMode for each worksheet:");
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Console.WriteLine($"- Worksheet \"{sheet.Name}\": Previous CalculationMode = {previousMode}");
                }

                // Set the calculation mode to Manual (applies to the whole workbook)
                workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Manual;
                Console.WriteLine("\nCalculationMode has been set to Manual for the workbook.");

                // Save the modified workbook
                workbook.Save(outputPath);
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