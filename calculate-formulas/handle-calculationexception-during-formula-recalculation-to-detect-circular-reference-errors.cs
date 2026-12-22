using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsExample
{
    class Program
    {
        static void Main(string[] args)
        {
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Ensure the input file exists before attempting to load it
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            Workbook workbook;
            try
            {
                // Load the workbook from the specified file
                workbook = new Workbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error loading workbook:");
                Console.WriteLine(ex.Message);
                return;
            }

            // Recalculate all formulas in the workbook
            try
            {
                workbook.CalculateFormula();
            }
            catch (Exception ex)
            {
                // Detect circular reference errors via message inspection
                if (!string.IsNullOrEmpty(ex.Message) &&
                    ex.Message.IndexOf("circular reference", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    Console.WriteLine("Circular reference detected during calculation:");
                    Console.WriteLine(ex.Message);
                    // Additional handling (logging, user notification, etc.) can be placed here
                }
                else
                {
                    // Re‑throw unexpected exceptions
                    throw;
                }
            }

            // Save the workbook after calculation
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error saving workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}