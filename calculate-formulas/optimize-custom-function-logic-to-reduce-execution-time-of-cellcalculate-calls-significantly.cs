// Title: Caching a user‑defined function in Aspose.Cells to accelerate Cell.Calculate performance in C#
// Common Searches: how to implement result caching for a custom Excel function in Aspose.Cells C# | measure performance difference between default and custom calculation engine in Aspose.Cells | optimize Cell.Calculate execution time for repeated MYFUNC calls | example of AbstractCalculationEngine with in‑memory cache for Aspose.Cells formulas | speed up Aspose.Cells formula evaluation using a cached custom engine
// Tags: custom calculation engine caching Aspose.Cells | user-defined function performance optimization C# | in‑memory cache for Excel formula results | Cell.Calculate speed improvement Aspose.Cells | AbstractCalculationEngine example with caching

using System;
using System.Collections.Generic;
using System.Text;
using Aspose.Cells;

namespace OptimizeCustomFunctionDemo
{
    // Custom calculation engine that caches results of the user‑defined function "MYFUNC"
    // and delegates all other functions to the default engine.
    // The sample creates a CachedCustomEngine that inherits AbstractCalculationEngine and intercepts the user‑defined function MYFUNC. It builds a cache key from the function name and its arguments (including handling ReferredArea ranges), returns a cached result when available, or computes the sum of numeric parameters multiplied by a constant, stores the result in an in‑memory dictionary, and assigns it to data.CalculatedValue. The program builds a workbook with thousands of MYFUNC formulas, measures calculation time using the default engine, then recreates the workbook and measures time with the cached custom engine, displaying the speed‑up factor and optionally saving the file.
    public class CachedCustomEngine : AbstractCalculationEngine
    {
        // Simple in‑memory cache: key = concatenated string of function name + parameters
        private readonly Dictionary<string, object> _cache = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);

        public override void Calculate(CalculationData data)
        {
            try
            {
                // Only intercept our custom function; let the default engine handle everything else.
                if (!string.Equals(data.FunctionName, "MYFUNC", StringComparison.OrdinalIgnoreCase))
                {
                    // Returning without setting CalculatedValue tells Aspose.Cells to use its built‑in engine.
                    return;
                }

                // Build a cache key from the function name and all parameter values.
                var keyBuilder = new StringBuilder();
                keyBuilder.Append(data.FunctionName.ToUpperInvariant());

                for (int i = 0; i < data.ParamCount; i++)
                {
                    object param = data.GetParamValue(i);

                    // If the parameter is a range, use the first cell value for the key.
                    if (param is ReferredArea area)
                    {
                        param = area.GetValue(0, 0);
                    }

                    keyBuilder.Append("|").Append(param?.ToString() ?? "null");
                }

                string cacheKey = keyBuilder.ToString();

                // Try to get the result from cache.
                if (_cache.TryGetValue(cacheKey, out object cachedResult))
                {
                    data.CalculatedValue = cachedResult;
                    return;
                }

                // ----- Begin of custom logic (simplified for performance) -----
                double sum = 0;

                for (int i = 0; i < data.ParamCount; i++)
                {
                    object param = data.GetParamValue(i);

                    if (param is ReferredArea area)
                    {
                        // Use only the first cell of the range for demonstration.
                        object val = area.GetValue(0, 0);
                        if (val is double d)
                            sum += d;
                        else if (double.TryParse(val?.ToString(), out double parsed))
                            sum += parsed;
                    }
                    else if (param is double d)
                    {
                        sum += d;
                    }
                    else if (double.TryParse(param?.ToString(), out double parsed))
                    {
                        sum += parsed;
                    }
                }

                // For demonstration we just return the sum multiplied by a constant.
                double result = sum * 1.23;
                // ----- End of custom logic -----

                // Store the result in cache for future calls with the same arguments.
                _cache[cacheKey] = result;

                // Set the calculated value so Aspose.Cells can write it back to the cell.
                data.CalculatedValue = result;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error in custom function calculation: {ex.Message}");
                // In case of error, let the default engine handle it.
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
                // 1. Create a workbook with a large number of formulas that use MYFUNC
                // -----------------------------------------------------------------
                const int rowCount = 5000; // Adjust to simulate heavy load
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                Cells cells = ws.Cells;

                // Fill column A with numbers 1..rowCount
                for (int i = 0; i < rowCount; i++)
                {
                    cells[i, 0].PutValue(i + 1);
                }

                // Column B will contain a call to the custom function MYFUNC(A1, A2)
                // Using two arguments to make the cache key non‑trivial.
                for (int i = 0; i < rowCount - 1; i++)
                {
                    string formula = $"=MYFUNC(A{i + 1}, A{i + 2})";
                    cells[i, 1].Formula = formula;
                }

                // -----------------------------------------------------------------
                // 2. Measure execution time with the default calculation engine
                // -----------------------------------------------------------------
                var defaultOptions = new CalculationOptions(); // No custom engine
                var swDefault = System.Diagnostics.Stopwatch.StartNew();

                // Calculate the whole worksheet (recursive = false – we only have one sheet)
                ws.CalculateFormula(defaultOptions, false);

                swDefault.Stop();
                Console.WriteLine($"Default engine calculation time: {swDefault.ElapsedMilliseconds} ms");
                Console.WriteLine($"Sample result (default engine) B1 = {cells[0, 1].StringValue}");

                // -----------------------------------------------------------------
                // 3. Reset the workbook (re‑create it) to get a clean state
                // -----------------------------------------------------------------
                wb = new Workbook();
                ws = wb.Worksheets[0];
                cells = ws.Cells;

                for (int i = 0; i < rowCount; i++)
                {
                    cells[i, 0].PutValue(i + 1);
                }
                for (int i = 0; i < rowCount - 1; i++)
                {
                    string formula = $"=MYFUNC(A{i + 1}, A{i + 2})";
                    cells[i, 1].Formula = formula;
                }

                // -----------------------------------------------------------------
                // 4. Measure execution time with the cached custom engine
                // -----------------------------------------------------------------
                var customOptions = new CalculationOptions
                {
                    CustomEngine = new CachedCustomEngine()
                };
                var swCustom = System.Diagnostics.Stopwatch.StartNew();

                ws.CalculateFormula(customOptions, false);

                swCustom.Stop();
                Console.WriteLine($"Custom cached engine calculation time: {swCustom.ElapsedMilliseconds} ms");
                Console.WriteLine($"Sample result (custom engine) B1 = {cells[0, 1].StringValue}");

                // -----------------------------------------------------------------
                // 5. Show speed‑up factor
                // -----------------------------------------------------------------
                if (swCustom.ElapsedMilliseconds > 0)
                {
                    double speedUp = (double)swDefault.ElapsedMilliseconds / swCustom.ElapsedMilliseconds;
                    Console.WriteLine($"Speed‑up factor: {speedUp:F2}x");
                }

                // -----------------------------------------------------------------
                // 6. Save the workbook (optional – demonstrates that the file is valid)
                // -----------------------------------------------------------------
                try
                {
                    wb.Save("OptimizedCustomFunctionDemo.xlsx", SaveFormat.Xlsx);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error saving workbook: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unhandled exception: {ex.Message}");
            }
        }
    }
}
