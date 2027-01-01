using System;
using System.IO;
using Aspose.Cells;

namespace CustomEngineTest
{
    // Custom calculation engine that overrides the built‑in SUM function.
    // All other functions are delegated to the default engine.
    public class MyCustomEngine : AbstractCalculationEngine
    {
        public override void Calculate(CalculationData data)
        {
            try
            {
                // Function name is case‑insensitive.
                string funcName = data.FunctionName?.Trim().ToUpperInvariant();

                if (funcName == "SUM")
                {
                    double sum = 0.0;
                    int paramCount = data.ParamCount;

                    for (int i = 0; i < paramCount; i++)
                    {
                        object param = data.GetParamValue(i);

                        // If the parameter is an array (range), iterate through its elements.
                        if (param is object[,] array)
                        {
                            foreach (object cellVal in array)
                            {
                                AddNumericValue(cellVal, ref sum);
                            }
                        }
                        else
                        {
                            // Single scalar parameter.
                            AddNumericValue(param, ref sum);
                        }
                    }

                    // Apply custom behavior: double the sum.
                    data.CalculatedValue = sum * 2;
                }
                // For any other function we do nothing – the default engine will handle it.
            }
            catch (Exception ex)
            {
                // In case of unexpected errors, let the default engine handle the function.
                Console.WriteLine($"Custom engine error: {ex.Message}");
            }
        }

        private void AddNumericValue(object value, ref double sum)
        {
            switch (value)
            {
                case double d:
                    sum += d;
                    break;
                case int i:
                    sum += i;
                    break;
                case string s when double.TryParse(s, out double parsed):
                    sum += parsed;
                    break;
            }
        }
    }

    class Program
    {
        static void Main()
        {
            try
            {
                // Create a new workbook and get the first worksheet.
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                Cells cells = ws.Cells;

                // Populate sample numeric data.
                cells["B1"].PutValue(2);
                cells["B2"].PutValue(3);
                cells["B3"].PutValue(5);

                // Formula that uses the built‑in SUM (should be overridden).
                cells["C1"].Formula = "=SUM(B1:B3)";

                // Formula that uses another built‑in function (should remain unchanged).
                cells["D1"].Formula = "=AVERAGE(B1:B3)";

                // Also test SUM inside a named range.
                int nameIdx = wb.Worksheets.Names.Add("MySum");
                Name mySumName = wb.Worksheets.Names[nameIdx];
                mySumName.RefersTo = "=SUM(B1:B3)";
                cells["E1"].Formula = "=MySum";

                // Set up calculation options with the custom engine.
                CalculationOptions options = new CalculationOptions
                {
                    CustomEngine = new MyCustomEngine()
                };

                // Perform calculation.
                wb.CalculateFormula(options);

                // Retrieve calculated values.
                double sumResult = cells["C1"].DoubleValue;      // Expected: (2+3+5)*2 = 20
                double avgResult = cells["D1"].DoubleValue;      // Expected: (2+3+5)/3 = 3.333...
                double nameSumResult = cells["E1"].DoubleValue;  // Expected: same as custom SUM = 20

                // Verify custom SUM behavior.
                if (Math.Abs(sumResult - 20.0) > 1e-9)
                    throw new Exception($"Custom SUM failed. Expected 20, got {sumResult}");

                // Verify that AVERAGE is unchanged.
                double expectedAvg = (2 + 3 + 5) / 3.0;
                if (Math.Abs(avgResult - expectedAvg) > 1e-9)
                    throw new Exception($"AVERAGE calculation failed. Expected {expectedAvg}, got {avgResult}");

                // Verify that SUM used via named range is also overridden.
                if (Math.Abs(nameSumResult - 20.0) > 1e-9)
                    throw new Exception($"Custom SUM via named range failed. Expected 20, got {nameSumResult}");

                // Output results to console.
                Console.WriteLine("Custom engine test passed.");
                Console.WriteLine($"C1 (Custom SUM)   = {sumResult}");
                Console.WriteLine($"D1 (AVERAGE)      = {avgResult}");
                Console.WriteLine($"E1 (Named SUM)    = {nameSumResult}");

                // Optionally save the workbook for visual inspection.
                string outputPath = "CustomEngineTestResult.xlsx";
                wb.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to {Path.GetFullPath(outputPath)}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}