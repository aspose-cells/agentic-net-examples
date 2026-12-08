// Title: Enable iterative calculation with 100 max iterations and a 0.001 convergence threshold using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set MaxIteration to 100 for iterative formulas | Configure MaxChange to 0.001 in Aspose.Cells workbook | Enable iterative calculation in an Excel file with Aspose.Cells .NET API | Force full recalculation after changing formula settings in Aspose.Cells | Save workbook after activating iterative calculation using Aspose.Cells
// Tags: Aspose.Cells FormulaSettings MaxIteration | Aspose.Cells iterative calculation configuration | Excel workbook iterative formula threshold Aspose | C# Aspose.Cells calculate formulas after settings change | Save modified workbook with iterative calculation Aspose

using System;
using Aspose.Cells;

namespace IterativeCalculationDemo
{
    // The example loads an existing Excel workbook, turns on iterative calculation, sets MaxIteration to 100 and MaxChange to 0.001 via the FormulaSettings object, forces a full recalculation, and saves the updated workbook to a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath;
            string outputPath;

            if (args.Length >= 1 && !string.IsNullOrWhiteSpace(args[0]))
            {
                inputPath = args[0];
                outputPath = System.IO.Path.Combine(
                    System.IO.Path.GetDirectoryName(inputPath) ?? Environment.CurrentDirectory,
                    System.IO.Path.GetFileNameWithoutExtension(inputPath) + "_Iterative.xlsx");
            }
            else
            {
                // Fallback to a sample file in the current directory
                inputPath = "sample.xlsx";
                outputPath = "sample_Iterative.xlsx";
                Console.WriteLine("No input file specified. Using default: " + inputPath);
            }

            // Verify that the input file exists
            if (!System.IO.File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Enable iterative calculation
                FormulaSettings formulaSettings = workbook.Settings.FormulaSettings;
                formulaSettings.EnableIterativeCalculation = true;   // Turn on iteration
                formulaSettings.MaxIteration = 100;                 // Maximum number of iterations
                formulaSettings.MaxChange = 0.001;                  // Convergence threshold

                // Optionally force a full calculation to apply the new settings immediately
                workbook.CalculateFormula();

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Iterative calculation enabled and workbook saved to \"{outputPath}\".");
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
