using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;

namespace FormulaBenchmark
{
    class Program
    {
        /// <summary>
        /// Entry point. Expects at least one argument: the path to the Excel file to benchmark.
        /// Optional second argument: number of calculation iterations (default = 1).
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: FormulaBenchmark.exe <input.xlsx> [iterations]");
                return;
            }

            string inputPath = args[0];
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: File not found - {inputPath}");
                return;
            }

            int iterations = 1;
            if (args.Length >= 2 && int.TryParse(args[1], out int parsed) && parsed > 0)
            {
                iterations = parsed;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // NOTE: In recent versions of Aspose.Cells the properties
                // EnableFastFormulaCalculation and UseThreadedCalculation have been removed.
                // The default calculation engine already provides high performance.
                // If needed, custom calculation options can be configured via CalculationOptions.

                // Warm‑up run to avoid one‑time overhead affecting the benchmark
                workbook.CalculateFormula();

                // Benchmark loop
                Stopwatch sw = Stopwatch.StartNew();
                for (int i = 0; i < iterations; i++)
                {
                    workbook.CalculateFormula();
                }
                sw.Stop();

                double totalMs = sw.Elapsed.TotalMilliseconds;
                double avgMs = totalMs / iterations;

                Console.WriteLine($"Calculated formulas {iterations} time(s) in {totalMs:F2} ms");
                Console.WriteLine($"Average per run: {avgMs:F2} ms");

                // Save the workbook with calculated values (optional)
                string outputPath = Path.Combine(
                    Path.GetDirectoryName(inputPath) ?? ".",
                    Path.GetFileNameWithoutExtension(inputPath) + "_Calculated.xlsx");

                workbook.Save(outputPath);
                Console.WriteLine($"Workbook with calculated values saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}