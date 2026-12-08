// Title: Enable iterative calculation with custom MaxIteration and MaxChange thresholds using Aspose.Cells for .NET
// Common Searches: Aspose.Cells enable iterative calculation and set max change threshold in C# | Configure MaxIteration and MaxChange for circular reference formulas with Aspose.Cells .NET | How to set calculation mode to Automatic and define convergence criteria in Aspose.Cells | C# example for calculating circular references using Aspose.Cells iterative settings | Aspose.Cells workbook.CalculateFormula with custom convergence parameters
// Tags: iterative calculation configuration Aspose.Cells | custom MaxChange threshold .NET | circular reference handling Aspose.Cells | automatic formula calculation mode Aspose.Cells | custom MaxIteration setting Aspose.Cells

using System;
using Aspose.Cells;

namespace IterativeCalculationDemo
{
    // The example creates a workbook, defines a circular reference between A1 and B1, enables iterative calculation, sets MaxIteration to 200 and MaxChange to 0.01, switches the calculation mode to Automatic, forces formula evaluation, reads the computed values, and saves the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            string outputPath = "IterativeCalculationResult.xlsx";

            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Set up a simple circular reference:
            // A1 = B1
            // B1 = A1 + 1
            cells["A1"].Formula = "B1";
            cells["B1"].Formula = "A1+1";

            // Enable iterative calculation and set custom parameters
            // EnableIterativeCalculation: true
            // MaxIteration: maximum number of iterations (e.g., 200)
            // MaxChange: maximum change threshold for convergence (e.g., 0.01)
            workbook.Settings.FormulaSettings.EnableIterativeCalculation = true;
            workbook.Settings.FormulaSettings.MaxIteration = 200;
            workbook.Settings.FormulaSettings.MaxChange = 0.01;

            // Optionally, you can also set the calculation mode to Automatic
            workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Automatic;

            try
            {
                // Force calculation of all formulas
                workbook.CalculateFormula();

                // Retrieve the calculated values
                double a1Value = cells["A1"].DoubleValue;
                double b1Value = cells["B1"].DoubleValue;

                Console.WriteLine($"Calculated A1: {a1Value}");
                Console.WriteLine($"Calculated B1: {b1Value}");

                // Save the workbook to verify the results
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during calculation:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
