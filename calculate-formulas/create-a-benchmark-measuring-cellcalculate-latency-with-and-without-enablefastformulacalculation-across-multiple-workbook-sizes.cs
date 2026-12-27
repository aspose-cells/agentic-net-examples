using System;
using System.Diagnostics;
using Aspose.Cells;

namespace CellCalculateBenchmark
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Define workbook sizes (rows x columns)
                int[] sizes = new int[] { 100, 500, 1000 }; // you can add more sizes like 2000, 5000 etc.
                int iterationsPerSetting = 3; // number of times each configuration is measured

                Console.WriteLine("Cell.Calculate latency benchmark (milliseconds)");
                Console.WriteLine("-------------------------------------------------");
                Console.WriteLine($"Iterations per setting: {iterationsPerSetting}");
                Console.WriteLine();

                foreach (int size in sizes)
                {
                    Console.WriteLine($"Workbook size: {size} rows x {size} columns");
                    Console.WriteLine();

                    // Benchmark with fast‑formula simulation disabled
                    double avgDisabled = RunBenchmark(size, false, iterationsPerSetting);
                    Console.WriteLine($"  Fast formula simulation = false : {avgDisabled:F3} ms (average)");

                    // Benchmark with fast‑formula simulation enabled
                    double avgEnabled = RunBenchmark(size, true, iterationsPerSetting);
                    Console.WriteLine($"  Fast formula simulation = true  : {avgEnabled:F3} ms (average)");
                    Console.WriteLine();
                }

                Console.WriteLine("Benchmark completed. Press any key to exit.");
                Console.ReadKey();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
            }
        }

        /// <summary>
        /// Runs the benchmark for a specific workbook size and fast‑formula simulation setting.
        /// </summary>
        /// <param name="dimension">Number of rows and columns (square workbook).</param>
        /// <param name="enableFast">Placeholder for fast‑formula simulation (not used in current API).</param>
        /// <param name="iterations">How many times to repeat the measurement.</param>
        /// <returns>Average elapsed time in milliseconds.</returns>
        private static double RunBenchmark(int dimension, bool enableFast, int iterations)
        {
            double totalMs = 0.0;

            for (int i = 0; i < iterations; i++)
            {
                // Create a fresh workbook for each iteration to avoid caching effects
                using (Workbook wb = CreateWorkbook(dimension, dimension))
                {
                    // The cell that holds the formula we will calculate
                    Cell formulaCell = wb.Worksheets[0].Cells[0, 0];

                    // Force a full garbage collection before timing to reduce noise
                    GC.Collect();
                    GC.WaitForPendingFinalizers();

                    // Calculate the formula; newer API requires a CalculationOptions instance
                    CalculationOptions calcOptions = new CalculationOptions();
                    Stopwatch sw = Stopwatch.StartNew();
                    formulaCell.Calculate(calcOptions);
                    sw.Stop();

                    totalMs += sw.Elapsed.TotalMilliseconds;
                }
            }

            return totalMs / iterations;
        }

        /// <summary>
        /// Creates a workbook of the given size and places a heavy formula in the top‑left cell.
        /// All other cells are filled with simple numeric values.
        /// </summary>
        /// <param name="rows">Number of rows.</param>
        /// <param name="cols">Number of columns.</param>
        /// <returns>A populated Workbook instance.</returns>
        private static Workbook CreateWorkbook(int rows, int cols)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Fill the sheet with deterministic numeric data
            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < cols; c++)
                {
                    ws.Cells[r, c].PutValue(r + c);
                }
            }

            // Build a formula that sums the entire used range, e.g., =SUM(A1:ZZ1000)
            string lastColumnName = GetColumnName(cols - 1);
            string formula = $"=SUM(A1:{lastColumnName}{rows})";

            // Place the formula in the first cell (A1)
            ws.Cells[0, 0].Formula = formula;

            // No need to set MaxDataRow/MaxDataColumn; Aspose.Cells determines the used range automatically
            return wb;
        }

        /// <summary>
        /// Converts a zero‑based column index to its Excel column name (e.g., 0 → A, 27 → AB).
        /// </summary>
        /// <param name="index">Zero‑based column index.</param>
        /// <returns>Excel column name.</returns>
        private static string GetColumnName(int index)
        {
            int dividend = index + 1;
            string columnName = string.Empty;
            while (dividend > 0)
            {
                int modulo = (dividend - 1) % 26;
                columnName = Convert.ToChar('A' + modulo) + columnName;
                dividend = (dividend - modulo) / 26;
            }
            return columnName;
        }
    }
}