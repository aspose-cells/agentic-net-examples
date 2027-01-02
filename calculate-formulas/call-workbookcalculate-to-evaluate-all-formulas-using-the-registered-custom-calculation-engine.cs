using System;
using Aspose.Cells;

namespace CustomCalculationEngineDemo
{
    // Custom calculation engine that handles the SUM function.
    // For any other function it falls back to the default calculation.
    public class SumOnlyEngine : AbstractCalculationEngine
    {
        public override void Calculate(CalculationData data)
        {
            // Check if the function to be calculated is SUM
            if (string.Equals(data.FunctionName, "SUM", StringComparison.OrdinalIgnoreCase))
            {
                double sum = 0.0;

                // Iterate through all parameters passed to the function
                for (int i = 0; i < data.ParamCount; i++)
                {
                    object paramValue = data.GetParamValue(i);

                    // Parameter may be a single numeric value
                    if (paramValue is double d)
                    {
                        sum += d;
                    }
                    // Or an array of numeric values (e.g., a range)
                    else if (paramValue is double[] arr)
                    {
                        foreach (double v in arr)
                            sum += v;
                    }
                    // Fallback: try to parse a string as a number
                    else if (paramValue is string s && double.TryParse(s, out double parsed))
                    {
                        sum += parsed;
                    }
                }

                // Set the calculated result back to the engine
                data.CalculatedValue = sum;
            }
            // If the function is not SUM, do nothing – Aspose.Cells will use its built‑in engine.
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and add some sample data.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate cells A1, A2, A3 with numeric values.
                sheet.Cells["A1"].PutValue(10);
                sheet.Cells["A2"].PutValue(20);
                sheet.Cells["A3"].PutValue(30);

                // Put a formula that uses SUM – this will be processed by our custom engine.
                sheet.Cells["B1"].Formula = "=SUM(A1:A3)";

                // ------------------------------------------------------------
                // 2. Register the custom calculation engine.
                // ------------------------------------------------------------
                // Create calculation options and assign the custom engine.
                CalculationOptions calcOptions = new CalculationOptions
                {
                    CustomEngine = new SumOnlyEngine()
                };

                // ------------------------------------------------------------
                // 3. Calculate all formulas in the workbook using the custom engine.
                // ------------------------------------------------------------
                // Use Workbook.CalculateFormula with the custom options.
                workbook.CalculateFormula(calcOptions);

                // ------------------------------------------------------------
                // 4. Retrieve and display the result.
                // ------------------------------------------------------------
                Console.WriteLine("Result of B1 (SUM of A1:A3) = " + sheet.Cells["B1"].Value);

                // Optional: Save the workbook to verify that the calculated value is persisted.
                string outPath = "CustomEngineResult.xlsx";
                workbook.Save(outPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outPath}'.");
            }
            catch (Exception ex)
            {
                // Any unexpected error is reported to the console – no failures are hidden.
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}