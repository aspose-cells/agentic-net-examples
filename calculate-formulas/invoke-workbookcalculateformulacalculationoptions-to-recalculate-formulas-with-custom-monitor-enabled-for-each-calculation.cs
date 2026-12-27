using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        try
        {
            // Verify that the input file exists before attempting to load it.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            // Load the workbook from the input file.
            Workbook workbook = new Workbook(inputPath);

            // Set up calculation options (monitoring is omitted because the interface is unavailable in this version).
            CalculationOptions calcOptions = new CalculationOptions();

            // Recalculate all formulas using the specified options.
            workbook.CalculateFormula(calcOptions);

            // Save the recalculated workbook to the output file.
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Handle any unexpected errors gracefully.
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}