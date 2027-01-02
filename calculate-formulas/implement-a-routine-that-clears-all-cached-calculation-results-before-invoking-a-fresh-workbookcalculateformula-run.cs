using System;
using System.IO;
using Aspose.Cells;

namespace ClearCalculationCacheDemo
{
    class Program
    {
        /// <summary>
        /// Clears any cached calculation results and forces a fresh calculation.
        /// </summary>
        /// <param name="workbook">The workbook whose cache should be cleared.</param>
        private static void ClearCacheAndRecalculate(Workbook workbook)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));

            // Recalculate all formulas from scratch. Aspose.Cells recalculates
            // without using any previously cached results.
            workbook.CalculateFormula();
        }

        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            try
            {
                // Ensure the input file exists before attempting to load it.
                if (!File.Exists(inputPath))
                {
                    Console.Error.WriteLine($"Input file not found: '{inputPath}'.");
                    return;
                }

                // Load the workbook from the input file.
                Workbook workbook = new Workbook(inputPath);

                // OPTIONAL: Show a value before clearing the cache (for demonstration).
                Console.WriteLine("Before recalculation:");
                Console.WriteLine($"Cell B2 value: {workbook.Worksheets[0].Cells["B2"].StringValue}");

                // Clear cached results and recalculate all formulas.
                ClearCacheAndRecalculate(workbook);

                // OPTIONAL: Show a value after recalculation.
                Console.WriteLine("\nAfter recalculation:");
                Console.WriteLine($"Cell B2 value: {workbook.Worksheets[0].Cells["B2"].StringValue}");

                // Save the workbook with the newly calculated values.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}