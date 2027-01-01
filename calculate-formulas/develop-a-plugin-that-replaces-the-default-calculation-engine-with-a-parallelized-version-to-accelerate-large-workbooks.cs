using System;
using System.Collections.Generic;
using System.IO;
using System.Threading.Tasks;
using Aspose.Cells;

namespace ParallelCalculationEngineDemo
{
    /// <summary>
    /// Demonstrates loading a workbook, calculating formulas, and saving the result.
    /// </summary>
    class Program
    {
        static void Main(string[] args)
        {
            // Simple argument handling
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: ParallelCalculationEngineDemo <input.xlsx> <output.xlsx>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Verify input file exists
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file '{inputPath}' does not exist.");
                return;
            }

            try
            {
                // Load the workbook using Aspose.Cells
                var workbook = new Workbook(inputPath);

                // NOTE:
                // The original example attempted to register a custom parallel sum function.
                // The current Aspose.Cells version does not expose the required CustomFunctionDefinition
                // or Workbook.CustomFunctions API, so the custom function registration has been omitted.
                // The workbook will be calculated using the built‑in calculation engine.

                // Trigger calculation for the whole workbook.
                workbook.CalculateFormula();

                // Save the processed workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook processed successfully. Saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during processing:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}