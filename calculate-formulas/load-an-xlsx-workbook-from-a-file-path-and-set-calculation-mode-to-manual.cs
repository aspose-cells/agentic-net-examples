using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Expect at least the input file path.
        if (args.Length == 0)
        {
            Console.WriteLine("Usage: Program <input.xlsx> [output.xlsx]");
            return;
        }

        string inputPath = args[0];
        string outputPath = args.Length > 1 ? args[1] : "output_manual_calc.xlsx";

        // Verify the input file exists.
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the specified file.
            Workbook workbook = new Workbook(inputPath);

            // Set the calculation mode to Manual.
            workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Manual;
            Console.WriteLine("Calculation mode set to Manual.");

            // Save the workbook to demonstrate that the setting persists.
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Report any errors that occur during loading, setting, or saving.
            Console.WriteLine($"An exception occurred: {ex.Message}");
        }
    }
}