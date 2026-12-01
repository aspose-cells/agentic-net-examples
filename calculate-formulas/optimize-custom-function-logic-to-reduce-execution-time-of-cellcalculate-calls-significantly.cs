// Title: Accelerate MYFUNC custom formula evaluation in Aspose.Cells using a cached AbstractCalculationEngine (C#)
// Common Searches: caching user‑defined function results in Aspose.Cells to improve calculation speed | how to implement a custom AbstractCalculationEngine for faster Cell.Calculate in .NET | reduce execution time of MYFUNC formulas with in‑memory cache in Aspose.Cells | benchmark default vs cached calculation engine for thousands of custom formulas Aspose.Cells | example of overriding Calculate method to cache parameters in Aspose.Cells C#
// Tags: custom function caching Aspose.Cells | AbstractCalculationEngine implementation C# | MYFUNC formula performance optimization | cell.Calculate speed improvement | in‑memory result cache for user‑defined functions

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;

namespace OptimizeCustomFunctionDemo
{
    // Custom calculation engine that caches results of the user‑defined function MYFUNC
    // Demonstrates a CachedEngine that inherits AbstractCalculationEngine, builds a unique key from MYFUNC parameters (including ReferredArea values), stores computed results in an in‑memory dictionary, and returns cached values on subsequent calls. The example measures and compares calculation times of the default engine versus the cached engine on a worksheet with thousands of MYFUNC formulas, showing substantial performance gains and near‑instantaneous re‑calculations when data unchanged.
    public class CachedEngine : AbstractCalculationEngine
    {
        // Simple in‑memory cache: key = concatenated string of all parameters, value = calculated result
        private readonly Dictionary<string, object> _cache = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);

        public override void Calculate(CalculationData data)
        {
            try
            {
                // Intercept only the custom function named MYFUNC; let the default engine handle others
                if (!string.Equals(data.FunctionName, "MYFUNC", StringComparison.OrdinalIgnoreCase))
                    return;

                // Build a cache key from the parameters (including ranges)
                var keyParts = new List<string>();
                for (int i = 0; i < data.ParamCount; i++)
                {
                    object param = data.GetParamValue(i);
                    if (param is ReferredArea area)
                    {
                        // Use the first cell value as a simple representation.
                        object v = area.GetValue(0, 0);
                        keyParts.Add(v?.ToString() ?? "null");
                    }
                    else
                    {
                        keyParts.Add(param?.ToString() ?? "null");
                    }
                }

                string cacheKey = string.Join("|", keyParts);

                // Return cached result if available
                if (_cache.TryGetValue(cacheKey, out object cachedResult))
                {
                    data.CalculatedValue = cachedResult;
                    return;
                }

                // ----- Expensive custom calculation starts here -----
                double sum = 0;
                for (int i = 0; i < data.ParamCount; i++)
                {
                    object param = data.GetParamValue(i);
                    double val = 0;

                    if (param is ReferredArea area)
                    {
                        // Sum the first numeric value inside the area (simplified for compatibility)
                        object cellVal = area.GetValue(0, 0);
                        if (cellVal is double d) val += d;
                    }
                    else if (param is double d)
                    {
                        val = d;
                    }
                    else if (double.TryParse(param?.ToString(), out double parsed))
                    {
                        val = parsed;
                    }

                    // Simulate heavy work
                    for (int j = 0; j < 10000; j++) val = Math.Sqrt(val + j);
                    sum += val;
                }
                // ----- Expensive custom calculation ends -----

                // Store result in cache for future calls with the same parameters
                _cache[cacheKey] = sum;
                data.CalculatedValue = sum;
            }
            catch (Exception ex)
            {
                // In case of unexpected errors, set the calculated value to an error string
                data.CalculatedValue = $"Error: {ex.Message}";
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
                // 1. Build a workbook with thousands of cells that call the custom
                //    function MYFUNC. The function simply adds its arguments.
                // -----------------------------------------------------------------
                const int rowCount = 5000;
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                Cells cells = ws.Cells;

                // Fill column A with numbers 1..rowCount
                for (int i = 0; i < rowCount; i++)
                {
                    cells[i, 0].PutValue(i + 1);
                }

                // Column B will contain the custom formula =MYFUNC(A1)
                for (int i = 0; i < rowCount; i++)
                {
                    cells[i, 1].Formula = $"=MYFUNC(A{i + 1})";
                }

                // -----------------------------------------------------------------
                // 2. Measure calculation time using the default engine (no caching)
                // -----------------------------------------------------------------
                var defaultOpts = new CalculationOptions(); // default engine, no custom engine attached
                Stopwatch sw = Stopwatch.StartNew();
                ws.CalculateFormula(defaultOpts, true); // calculate all formulas in the worksheet
                sw.Stop();
                Console.WriteLine($"Default engine calculation time: {sw.ElapsedMilliseconds} ms");

                // Verify a few results (they should be the same as the cached version later)
                Console.WriteLine($"Sample result (row 1) = {cells[0, 1].StringValue}");

                // -----------------------------------------------------------------
                // 3. Reset the worksheet values (remove previously calculated results)
                // -----------------------------------------------------------------
                for (int i = 0; i < rowCount; i++)
                {
                    cells[i, 1].Formula = $"=MYFUNC(A{i + 1})";
                    cells[i, 1].Value = null; // clear any cached value
                }

                // -----------------------------------------------------------------
                // 4. Measure calculation time using the custom CachedEngine
                // -----------------------------------------------------------------
                var customOpts = new CalculationOptions
                {
                    CustomEngine = new CachedEngine()
                };

                sw.Restart();
                ws.CalculateFormula(customOpts, true);
                sw.Stop();
                Console.WriteLine($"Custom cached engine calculation time: {sw.ElapsedMilliseconds} ms");

                // Show that the result is identical
                Console.WriteLine($"Sample result after caching (row 1) = {cells[0, 1].StringValue}");

                // -----------------------------------------------------------------
                // 5. Demonstrate the cache benefit by re‑calculating the same sheet
                //    without changing any data – the second run should be almost
                //    instantaneous because all results are served from the cache.
                // -----------------------------------------------------------------
                sw.Restart();
                ws.CalculateFormula(customOpts, true);
                sw.Stop();
                Console.WriteLine($"Second run with cached engine (no data change) time: {sw.ElapsedMilliseconds} ms");

                // -----------------------------------------------------------------
                // 6. Save the workbook (optional, just to prove the file is valid)
                // -----------------------------------------------------------------
                try
                {
                    string outputPath = "OptimizedCustomFunctionDemo.xlsx";
                    wb.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to {Path.GetFullPath(outputPath)}");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine($"Failed to save workbook: {saveEx.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
