using System;
using Aspose.Cells;

class FormulaEvaluationExample
{
    static void Main()
    {
        // Create a new workbook (in-memory, no file needed)
        Workbook workbook = new Workbook();

        // Access the first worksheet
        Worksheet sheet = workbook.Worksheets[0];

        // Prepare custom calculation options
        CalculationOptions calcOptions = new CalculationOptions();
        // Example: ignore errors during calculation
        calcOptions.IgnoreError = true;
        // Example: set the calculation engine to use iterative calculation if needed
        // calcOptions.IterativeCalculation = true;

        // Formula to evaluate (does not need to exist in the worksheet)
        string formula = "=SUM(1, 2, 3) + POWER(2, 3)";

        // Evaluate the formula using the custom options
        object result = sheet.CalculateFormula(formula, calcOptions);

        // Output the result
        Console.WriteLine($"Result of formula '{formula}' is: {result}");
    }
}