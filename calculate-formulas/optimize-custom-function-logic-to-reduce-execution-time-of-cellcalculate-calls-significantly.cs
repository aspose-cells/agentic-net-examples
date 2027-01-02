using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCustomFunctionOptimization
{
    // Naïve implementation – recalculates the sum every time the function is called.
    public class NaiveEngine : AbstractCalculationEngine
    {
        public override void Calculate(CalculationData data)
        {
            try
            {
                if (data.FunctionName.Equals("MYFUNC", StringComparison.OrdinalIgnoreCase))
                {
                    double sum = 0;
                    for (int i = 0; i < data.ParamCount; i++)
                    {
                        object param = data.GetParamValue(i);
                        // Parameter can be a single value or a referred area (range)
                        if (param is ReferredArea area)
                        {
                            // Calculate row/column counts from start/end positions
                            int rowCount = area.EndRow - area.StartRow + 1;
                            int colCount = area.EndColumn - area.StartColumn + 1;

                            // Iterate over all cells in the area
                            for (int r = 0; r < rowCount; r++)
                            {
                                for (int c = 0; c < colCount; c++)
                                {
                                    object val = area.GetValue(r, c);
                                    if (val is double d)
                                        sum += d;
                                }
                            }
                        }
                        else if (param is double d)
                        {
                            sum += d;
                        }
                    }
                    data.CalculatedValue = sum;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"NaiveEngine error: {ex.Message}");
                data.CalculatedValue = 0;
            }
        }
    }

    // Optimized implementation – caches the result for identical ranges.
    public class OptimizedEngine : AbstractCalculationEngine
    {
        // Simple cache keyed by a string that uniquely identifies a range.
        private readonly Dictionary<string, double> _cache = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);

        public override void Calculate(CalculationData data)
        {
            try
            {
                if (data.FunctionName.Equals("MYFUNC", StringComparison.OrdinalIgnoreCase))
                {
                    // This custom function expects exactly one parameter – a range.
                    if (data.ParamCount != 1)
                    {
                        data.CalculatedValue = 0;
                        return;
                    }

                    object param = data.GetParamValue(0);
                    if (param is ReferredArea area)
                    {
                        // Build a cache key from the area coordinates.
                        string key = $"{area.StartRow}:{area.StartColumn}:{area.EndRow}:{area.EndColumn}";
                        if (!_cache.TryGetValue(key, out double sum))
                        {
                            int rowCount = area.EndRow - area.StartRow + 1;
                            int colCount = area.EndColumn - area.StartColumn + 1;
                            sum = 0;
                            for (int r = 0; r < rowCount; r++)
                            {
                                for (int c = 0; c < colCount; c++)
                                {
                                    object val = area.GetValue(r, c);
                                    if (val is double d)
                                        sum += d;
                                }
                            }
                            _cache[key] = sum; // Store for future calls.
                        }
                        data.CalculatedValue = sum;
                    }
                    else if (param is double d)
                    {
                        data.CalculatedValue = d;
                    }
                    else
                    {
                        data.CalculatedValue = 0;
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"OptimizedEngine error: {ex.Message}");
                data.CalculatedValue = 0;
            }
        }
    }

    class Program
    {
        static void Main()
        {
            try
            {
                // Prepare a workbook with sample data.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                const int dataRows = 1000;
                const int formulaRows = 5000;

                // Fill column A with numbers 1..dataRows.
                for (int i = 0; i < dataRows; i++)
                {
                    cells[i, 0].PutValue(i + 1); // A1, A2, ...
                }

                // In column B we place the same custom formula many times.
                // The formula uses the custom function MYFUNC to sum the whole column A.
                string formula = "=MYFUNC(A1:A1000)";
                for (int i = 0; i < formulaRows; i++)
                {
                    cells[i, 1].Formula = formula; // B1, B2, ...
                }

                // -----------------------------------------------------------------
                // 1. Run calculation with the naïve engine.
                // -----------------------------------------------------------------
                Console.WriteLine("Running calculation with NaïveEngine...");
                var naiveEngine = new NaiveEngine();
                var naiveOptions = new CalculationOptions { CustomEngine = naiveEngine };
                Stopwatch swNaive = Stopwatch.StartNew();
                sheet.CalculateFormula(naiveOptions, true);
                swNaive.Stop();

                // Verify a result cell.
                Console.WriteLine($"Result in B1 (Naïve): {cells[0, 1].StringValue}");
                Console.WriteLine($"NaïveEngine elapsed: {swNaive.ElapsedMilliseconds} ms");

                // -----------------------------------------------------------------
                // 2. Run calculation with the optimized engine.
                // -----------------------------------------------------------------
                // Reset the workbook to force re‑calculation.
                // (Simplest way: reload the workbook from memory.)
                using (MemoryStream ms = new MemoryStream())
                {
                    workbook.Save(ms, SaveFormat.Xlsx);
                    ms.Position = 0;

                    Workbook workbook2 = new Workbook(ms);
                    Worksheet sheet2 = workbook2.Worksheets[0];
                    Cells cells2 = sheet2.Cells;

                    Console.WriteLine("\nRunning calculation with OptimizedEngine...");
                    var optimizedEngine = new OptimizedEngine();
                    var optimizedOptions = new CalculationOptions { CustomEngine = optimizedEngine };
                    Stopwatch swOptimized = Stopwatch.StartNew();
                    sheet2.CalculateFormula(optimizedOptions, true);
                    swOptimized.Stop();

                    Console.WriteLine($"Result in B1 (Optimized): {cells2[0, 1].StringValue}");
                    Console.WriteLine($"OptimizedEngine elapsed: {swOptimized.ElapsedMilliseconds} ms");

                    // -----------------------------------------------------------------
                    // 3. Save the workbook that used the optimized engine for inspection.
                    // -----------------------------------------------------------------
                    string outPath = "OptimizedCustomFunction.xlsx";
                    string outDir = Path.GetDirectoryName(outPath);
                    if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
                    {
                        Directory.CreateDirectory(outDir);
                    }
                    workbook2.Save(outPath, SaveFormat.Xlsx);
                    Console.WriteLine($"\nOptimized workbook saved to: {outPath}");

                    // -----------------------------------------------------------------
                    // 4. Summary
                    // -----------------------------------------------------------------
                    Console.WriteLine("\n=== Summary ===");
                    Console.WriteLine($"Naïve engine time      : {swNaive.ElapsedMilliseconds} ms");
                    Console.WriteLine($"Optimized engine time : {swOptimized.ElapsedMilliseconds} ms");
                    double improvement = swNaive.ElapsedMilliseconds > 0
                        ? 100.0 * (swNaive.ElapsedMilliseconds - swOptimized.ElapsedMilliseconds) / swNaive.ElapsedMilliseconds
                        : 0;
                    Console.WriteLine($"Performance improvement: {improvement:F2}%");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}