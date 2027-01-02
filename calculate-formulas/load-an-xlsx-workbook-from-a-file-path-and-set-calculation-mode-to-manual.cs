using System;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Determine the input file path
        string inputPath;
        if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
        {
            inputPath = args[0];
        }
        else
        {
            // Default path – change as needed
            inputPath = "input.xlsx";
        }

        // Verify that the file exists before attempting to load it
        if (!System.IO.File.Exists(inputPath))
        {
            Console.Error.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the specified XLSX file
            Workbook workbook = new Workbook(inputPath);

            // Set the calculation mode to Manual
            workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Manual;

            // Optionally, save the workbook to a new file to confirm the change
            string outputPath = System.IO.Path.Combine(
                System.IO.Path.GetDirectoryName(inputPath) ?? string.Empty,
                System.IO.Path.GetFileNameWithoutExtension(inputPath) + "_Manual.xlsx");

            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook loaded successfully from \"{inputPath}\".");
            Console.WriteLine("Calculation mode set to Manual.");
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Report any unexpected errors without suppressing them
            Console.Error.WriteLine($"An exception occurred: {ex.Message}");
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}