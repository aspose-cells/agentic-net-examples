using System;
using Aspose.Cells;

namespace CustomCalculationEngineDemo
{
    // Custom function definition (optional, required for some scenarios)
    public class MyCustomFunctionDefinition : CustomFunctionDefinition
    {
        // No array‑mode parameters for this simple example
        public override int[] GetArrayModeParameters(string functionName)
        {
            return Array.Empty<int>();
        }
    }

    // Custom calculation engine that handles unknown functions
    public class MyCustomEngine : AbstractCalculationEngine
    {
        public override void Calculate(CalculationData data)
        {
            // Check the function name (case‑insensitive)
            if (string.Equals(data.FunctionName, "MYFUNC", StringComparison.OrdinalIgnoreCase))
            {
                // Example implementation: sum all numeric parameters
                double result = 0;

                for (int i = 0; i < data.ParamCount; i++)
                {
                    object param = data.GetParamValue(i);

                    // The parameter may be a scalar value or a range (object[,])
                    if (param is double d)
                    {
                        result += d;
                    }
                    else if (param is int iVal)
                    {
                        result += iVal;
                    }
                    else if (param is string s && double.TryParse(s, out double parsed))
                    {
                        result += parsed;
                    }
                    else if (param is object[,] array)
                    {
                        // Iterate through the array and sum numeric values
                        foreach (object cellVal in array)
                        {
                            if (cellVal is double d2) result += d2;
                            else if (cellVal is int i2) result += i2;
                            else if (cellVal is string s2 && double.TryParse(s2, out double p2)) result += p2;
                        }
                    }
                }

                // Set the calculated value back to the engine
                data.CalculatedValue = result;
            }
            else
            {
                // For any other unknown function, return an error string
                data.CalculatedValue = $"#NAME? (Unsupported function {data.FunctionName})";
            }
        }
    }

    class Program
    {
        static void Main()
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and populate some sample data
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                cells["A1"].PutValue(10);
                cells["B1"].PutValue(20);
                cells["A2"].PutValue(5);
                cells["B2"].PutValue(15);

                // -----------------------------------------------------------------
                // 2. Insert a formula that uses a missing/custom function
                // -----------------------------------------------------------------
                // The formula references two cells and a custom function MYFUNC
                cells["C1"].Formula = "=MYFUNC(A1,B1)";   // Expected result: 30
                cells["C2"].Formula = "=MYFUNC(A2,B2)";   // Expected result: 20

                // -----------------------------------------------------------------
                // 3. Prepare calculation options with the custom engine
                // -----------------------------------------------------------------
                CalculationOptions calcOptions = new CalculationOptions
                {
                    // Attach our custom engine
                    CustomEngine = new MyCustomEngine()
                };

                // Optional: register a custom function definition (helps HasCustomFunction detection)
                workbook.UpdateCustomFunctionDefinition(new MyCustomFunctionDefinition());

                // -----------------------------------------------------------------
                // 4. Perform calculation
                // -----------------------------------------------------------------
                workbook.CalculateFormula(calcOptions);

                // -----------------------------------------------------------------
                // 5. Output the results
                // -----------------------------------------------------------------
                Console.WriteLine("Result of C1 (MYFUNC(A1,B1)): " + cells["C1"].Value);
                Console.WriteLine("Result of C2 (MYFUNC(A2,B2)): " + cells["C2"].Value);

                // Verify that the workbook reports custom functions
                Console.WriteLine("Workbook reports custom functions: " + workbook.HasCustomFunction);
                Console.WriteLine("Cell C1 reports custom function: " + cells["C1"].HasCustomFunction);
                Console.WriteLine("Cell C2 reports custom function: " + cells["C2"].HasCustomFunction);

                // Save the workbook (optional, demonstrates that the calculated values are persisted)
                workbook.Save("CustomEngineResult.xlsx", SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}