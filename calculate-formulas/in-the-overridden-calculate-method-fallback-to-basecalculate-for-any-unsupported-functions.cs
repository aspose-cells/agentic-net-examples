using System;
using Aspose.Cells;

namespace CustomFunctionDemo
{
    // Custom calculation engine that handles a user‑defined function "MYFUNC".
    // For any other function it does nothing, allowing the default engine to calculate it.
    public class MyCustomEngine : AbstractCalculationEngine
    {
        public override void Calculate(CalculationData data)
        {
            try
            {
                // Check if the function name matches our custom function (case‑insensitive).
                if (string.Equals(data.FunctionName, "MYFUNC", StringComparison.OrdinalIgnoreCase))
                {
                    // Simple example: MYFUNC returns the sum of all numeric arguments.
                    double sum = 0;
                    for (int i = 0; i < data.ParamCount; i++)
                    {
                        object param = data.GetParamValue(i);

                        // Direct numeric values.
                        if (param is double d)
                        {
                            sum += d;
                        }
                        else if (param is int iVal)
                        {
                            sum += iVal;
                        }
                        // Numeric strings.
                        else if (param is string s && double.TryParse(s, out double parsed))
                        {
                            sum += parsed;
                        }
                        // Ranges represented as a 2‑D object array.
                        else if (param is object[,] arr)
                        {
                            foreach (var cellVal in arr)
                            {
                                if (cellVal is double d2) sum += d2;
                                else if (cellVal is int i2) sum += i2;
                                else if (cellVal is string s2 && double.TryParse(s2, out double p2)) sum += p2;
                            }
                        }
                    }

                    // Set the calculated result for the custom function.
                    data.CalculatedValue = sum;
                }
                // For all other functions we simply exit; the default calculation engine will handle them.
            }
            catch (Exception ex)
            {
                // In case of unexpected errors, log or handle as needed.
                Console.WriteLine($"Error in custom engine: {ex.Message}");
            }
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and obtain the first worksheet.
                Workbook wb = new Workbook();
                Worksheet sheet = wb.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate some sample data.
                cells["A1"].PutValue(10);
                cells["A2"].PutValue(20);
                cells["A3"].PutValue(30);
                cells["B1"].PutValue(5);
                cells["B2"].PutValue(15);
                cells["B3"].PutValue(25);

                // Use a standard Excel function (SUM) and the custom function (MYFUNC).
                cells["C1"].Formula = "=SUM(A1:A3)";          // Expected result: 60
                cells["C2"].Formula = "=MYFUNC(A1:A3)";      // Expected result: 60 (custom sum)
                cells["C3"].Formula = "=MYFUNC(A1, B1)";     // Expected result: 15 (10 + 5)
                cells["C4"].Formula = "=AVERAGE(A1:A3)";     // Expected result: 20 (fallback to base)

                // Configure calculation options to use our custom engine.
                CalculationOptions options = new CalculationOptions
                {
                    CustomEngine = new MyCustomEngine()
                };

                // Perform formula calculation.
                wb.CalculateFormula(options);

                // Output the results to the console.
                Console.WriteLine("C1 (SUM)          = " + cells["C1"].Value);
                Console.WriteLine("C2 (MYFUNC range) = " + cells["C2"].Value);
                Console.WriteLine("C3 (MYFUNC args)  = " + cells["C3"].Value);
                Console.WriteLine("C4 (AVERAGE)      = " + cells["C4"].Value);

                // Save the workbook to verify the calculated values.
                wb.Save("CustomFunctionDemo.xlsx", SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unhandled exception: {ex.Message}");
            }
        }
    }
}