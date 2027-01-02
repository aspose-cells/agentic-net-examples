using System;
using Aspose.Cells;

namespace WorksheetCalculateFormulaDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Prepare a workbook (no external file is required for the demo)
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 2. Create a custom CalculationOptions instance.
                //    IgnoreError = true prevents exceptions for unsupported functions.
                // ------------------------------------------------------------
                CalculationOptions calcOptions = new CalculationOptions
                {
                    IgnoreError = true
                };

                // ------------------------------------------------------------
                // 3. Evaluate a simple formula without inserting it permanently.
                //    We place it in a temporary cell, calculate, then read the value.
                // ------------------------------------------------------------
                string simpleFormula = "=SUM(10, 20, 30)";
                Cell tempCell = worksheet.Cells["A1"];
                tempCell.Formula = simpleFormula;

                // Apply the custom calculation options and recalculate the workbook.
                workbook.CalculateFormula(calcOptions);

                Console.WriteLine($"Formula: {simpleFormula}");
                Console.WriteLine($"Result (using temporary cell): {tempCell.Value}");

                // ------------------------------------------------------------
                // 4. Demonstrate IgnoreError by using an unknown function.
                // ------------------------------------------------------------
                string unknownFormula = "=UNKNOWNFUNC(5)";
                tempCell.Formula = unknownFormula;

                // Re‑calculate with the same options.
                workbook.CalculateFormula(calcOptions);

                // The cell now contains the error string because IgnoreError = true.
                Console.WriteLine($"Formula: {unknownFormula}");
                Console.WriteLine($"Result (using IgnoreError): {tempCell.StringValue}");

                // Clean up the temporary cell (optional).
                tempCell.Formula = string.Empty;

                // ------------------------------------------------------------
                // 5. Keep the console window open when running from an IDE.
                // ------------------------------------------------------------
                Console.WriteLine("\nPress any key to exit...");
                Console.ReadKey();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }

    // --------------------------------------------------------------------
    // OPTIONAL: Example of a custom calculation engine.
    // Uncomment and use if you need to handle custom functions.
    // --------------------------------------------------------------------
    /*
    public class MyCustomEngine : AbstractCalculationEngine
    {
        public override void Calculate(CalculationData data)
        {
            if (data.FunctionName.Equals("MYFUNC", StringComparison.OrdinalIgnoreCase))
            {
                double sum = 0;
                for (int i = 0; i < data.ParametersCount; i++)
                {
                    if (data.GetParamValue(i) is double d)
                        sum += d;
                }
                data.SetResult(sum);
                return;
            }
            base.Calculate(data);
        }
    }
    */
}