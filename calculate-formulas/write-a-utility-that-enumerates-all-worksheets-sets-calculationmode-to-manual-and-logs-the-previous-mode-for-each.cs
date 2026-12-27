using System;
using Aspose.Cells;

namespace WorksheetCalculationModeUtility
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 1 || args.Length > 2)
            {
                Console.WriteLine("Usage: WorksheetCalculationModeUtility <input.xlsx> [output.xlsx]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length == 2 ? args[1] : inputPath; // overwrite if no output supplied

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Capture the current calculation mode (global for the workbook)
                CalcModeType previousMode = workbook.Settings.FormulaSettings.CalculationMode;

                // Enumerate all worksheets and log the previous mode for each
                Console.WriteLine("Enumerating worksheets and logging previous calculation mode:");
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Console.WriteLine($"- Worksheet \"{sheet.Name}\": Previous CalculationMode = {previousMode}");
                }

                // Set the calculation mode to Manual
                workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Manual;
                Console.WriteLine($"Workbook calculation mode changed to {CalcModeType.Manual}.");

                // Save the workbook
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