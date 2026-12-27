using System;
using System.IO;
using Aspose.Cells;

namespace CustomCalculationEngineDemo
{
    // Custom calculation engine that provides implementation for missing functions.
    public class MyCustomCalculationEngine : AbstractCalculationEngine
    {
        // This method is called by Aspose.Cells for each custom function encountered during calculation.
        public override void Calculate(CalculationData data)
        {
            // Get the function name in a case‑insensitive manner.
            string functionName = data.FunctionName?.Trim().ToUpperInvariant();

            if (string.IsNullOrEmpty(functionName))
            {
                // No function name – treat as error.
                data.CalculatedValue = "#NAME?";
                return;
            }

            // Example custom function: MYFUNC – returns the sum of all numeric parameters.
            if (functionName == "MYFUNC")
            {
                double sum = 0;

                // Iterate over all parameters supplied to the function.
                for (int i = 0; i < data.ParamCount; i++)
                {
                    object param = data.GetParamValue(i);

                    // The parameter may be a scalar value, a range (object[,]) or a string.
                    if (param is double d)
                    {
                        sum += d;
                    }
                    else if (param is int iVal)
                    {
                        sum += iVal;
                    }
                    else if (param is string s && double.TryParse(s, out double parsed))
                    {
                        sum += parsed;
                    }
                    else if (param is object[,] array)
                    {
                        // If the parameter is a range, sum all numeric cells in the array.
                        foreach (object cellVal in array)
                        {
                            if (cellVal is double cd) sum += cd;
                            else if (cellVal is int ci) sum += ci;
                            else if (cellVal is string cs && double.TryParse(cs, out double cp)) sum += cp;
                        }
                    }
                    // Non‑numeric values are ignored for this simple demo.
                }

                // Set the calculated result back to the engine.
                data.CalculatedValue = sum;
                return;
            }

            // If the function is not recognized, return a #NAME? error.
            data.CalculatedValue = "#NAME?";
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the workbook. If the file does not exist, we will create a new workbook.
                string workbookPath = "CustomEngineDemo.xlsx";

                Workbook workbook;
                if (File.Exists(workbookPath))
                {
                    workbook = new Workbook(workbookPath);
                    Console.WriteLine($"Loaded workbook from \"{workbookPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Console.WriteLine("Created a new workbook.");
                }

                // Access the first worksheet.
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate some sample data.
                cells["A1"].PutValue(10);
                cells["A2"].PutValue(20);
                cells["A3"].PutValue(30);
                cells["B1"].PutValue(5);
                cells["B2"].PutValue(15);
                cells["B3"].PutValue(25);

                // Set a formula that uses a missing (custom) function MYFUNC.
                // The formula sums the values in column A and column B using the custom function.
                cells["C1"].Formula = "=MYFUNC(A1:A3, B1:B3)";

                // Before calculation, show the raw formula.
                Console.WriteLine($"Cell C1 formula before calculation: {cells["C1"].Formula}");

                // Verify that the workbook indeed contains a custom function.
                bool hasCustom = workbook.HasCustomFunction;
                Console.WriteLine($"Workbook reports having custom function: {hasCustom}");

                // Create an instance of the custom calculation engine.
                var customEngine = new MyCustomCalculationEngine();

                // Attach the engine to CalculationOptions.
                CalculationOptions calcOptions = new CalculationOptions
                {
                    CustomEngine = customEngine,
                    // Optional: ignore errors for unsupported built‑in functions.
                    IgnoreError = true
                };

                // Perform calculation using the custom engine.
                workbook.CalculateFormula(calcOptions);

                // Output the result of the custom function.
                Console.WriteLine($"Result of custom function in C1: {cells["C1"].Value}");

                // Save the workbook to verify the calculated value is persisted.
                workbook.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{workbookPath}\".");
            }
            catch (Exception ex)
            {
                // Any unexpected exception should be reported.
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}