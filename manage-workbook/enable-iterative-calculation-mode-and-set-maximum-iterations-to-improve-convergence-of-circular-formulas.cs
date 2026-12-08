// Title: Enable iterative calculation and set maximum iterations for circular formulas using Aspose.Cells in C#
// Common Searches: Aspose.Cells enable iterative calculation for circular references C# | Set maximum iteration count for formula recalculation using Aspose.Cells .NET | Configure max change tolerance in Aspose.Cells workbook settings | Force full formula calculation after changing iterative settings Aspose.Cells | Save workbook after enabling iterative calculation with Aspose.Cells
// Tags: iterative calculation mode Aspose.Cells | iteration limit setting formula engine | circular reference handling Aspose.Cells | convergence tolerance max change | full workbook recalculation Aspose.Cells

using System;
using Aspose.Cells;

namespace IterativeCalculationDemo
{
    // The example loads an Excel workbook with Aspose.Cells, enables iterative calculation to resolve circular references, sets a custom maximum iteration count and convergence tolerance, forces a full formula recalculation, and saves the updated workbook.
    class Program
    {
        /// <param name="args">
        /// args[0] - path to the input workbook (required)
        /// args[1] - path to the output workbook (optional, defaults to "output.xlsx")
        /// </param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args == null || args.Length == 0)
            {
                Console.WriteLine("Usage: IterativeCalculationDemo <inputWorkbookPath> [outputWorkbookPath]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(inputPath);

                // Enable iterative calculation to resolve circular references
                workbook.Settings.FormulaSettings.EnableIterativeCalculation = true;

                // Set the maximum number of iterations (default is 100; adjust as needed)
                workbook.Settings.FormulaSettings.MaxIteration = 200;

                // Optionally, set the maximum change tolerance for convergence
                // Smaller values increase precision but may require more iterations
                workbook.Settings.FormulaSettings.MaxChange = 0.001;

                // Force a full calculation to apply the new settings immediately
                workbook.CalculateFormula();

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook processed successfully.");
                Console.WriteLine($"Input : {inputPath}");
                Console.WriteLine($"Output: {outputPath}");
                Console.WriteLine($"Iterative Calculation Enabled: {workbook.Settings.FormulaSettings.EnableIterativeCalculation}");
                Console.WriteLine($"Maximum Iterations       : {workbook.Settings.FormulaSettings.MaxIteration}");
                Console.WriteLine($"Maximum Change (tolerance): {workbook.Settings.FormulaSettings.MaxChange}");
            }
            catch (Exception ex)
            {
                // Output detailed error information
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
