using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        // Verify that the input file exists before attempting to load it
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file \"{inputPath}\" not found.");
            return;
        }

        Workbook workbook;
        try
        {
            // Load the existing workbook
            workbook = new Workbook(inputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load workbook: {ex.Message}");
            return;
        }

        try
        {
            // Optional: configure calculation options
            var calcOptions = new CalculationOptions
            {
                // Enable recursive calculation if needed
                Recursive = true
            };

            // Perform formula calculation
            workbook.CalculateFormula(calcOptions);
        }
        catch (Exception ex)
        {
            // Handle any errors that occur during calculation
            Console.WriteLine($"Formula calculation error: {ex.Message}");
        }

        try
        {
            // Save the workbook after calculation (or after handling errors)
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}