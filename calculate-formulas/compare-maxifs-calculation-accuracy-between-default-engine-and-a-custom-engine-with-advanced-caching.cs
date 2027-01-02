using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace MaxIfsComparison
{
    /// <summary>
    /// Simple custom calculator that caches formula results to avoid repeated calculations.
    /// </summary>
    public static class CustomCalculator
    {
        // Cache: formula text → calculated value
        private static readonly Dictionary<string, object> _cache = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);

        /// <summary>
        /// Calculates the workbook formulas, using cached values when possible.
        /// </summary>
        /// <param name="workbook">The workbook to calculate.</param>
        public static void CalculateWithCache(Workbook workbook)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));

            // Iterate through all cells that contain formulas.
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;
                foreach (Cell cell in cells)
                {
                    if (string.IsNullOrEmpty(cell.Formula)) continue;

                    // If we already have a cached result for this exact formula, reuse it.
                    if (_cache.TryGetValue(cell.Formula, out object cachedValue))
                    {
                        cell.PutValue(cachedValue);
                        continue;
                    }

                    // Otherwise let Aspose.Cells calculate the formula.
                    workbook.CalculateFormula();

                    // Store the newly calculated value in the cache.
                    _cache[cell.Formula] = cell.Value;
                }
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
                // 1. Prepare a sample workbook with data and a MAXIFS formula
                // -----------------------------------------------------------------
                const string filePath = "MaxIfsSample.xlsx";

                // Create workbook and fill data
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                Cells cells = ws.Cells;

                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Score");
                cells["C1"].PutValue("Value");

                string[] categories = { "A", "B", "A", "C", "B" };
                double[] scores = { 4, 2, 5, 3, 6 };
                double[] values = { 10, 20, 30, 40, 50 };

                for (int i = 0; i < categories.Length; i++)
                {
                    int row = i + 2; // data starts at row 2
                    cells[$"A{row}"].PutValue(categories[i]);
                    cells[$"B{row}"].PutValue(scores[i]);
                    cells[$"C{row}"].PutValue(values[i]);
                }

                // MAXIFS formula: =MAXIFS(C2:C6, A2:A6, "A", B2:B6, ">=4")
                cells["D2"].Formula = "=MAXIFS(C2:C6, A2:A6, \"A\", B2:B6, \">=4\")";

                // Save the workbook (used later for the custom calculation)
                wb.Save(filePath, SaveFormat.Xlsx);

                // -----------------------------------------------------------------
                // 2. Calculate using the default Aspose.Cells engine
                // -----------------------------------------------------------------
                wb.CalculateFormula();
                object defaultResult = cells["D2"].Value;
                Console.WriteLine($"Default engine result (cell D2): {defaultResult}");

                // -----------------------------------------------------------------
                // 3. Calculate using the custom caching engine
                // -----------------------------------------------------------------
                if (!File.Exists(filePath))
                {
                    Console.WriteLine($"Error: File '{filePath}' not found.");
                    return;
                }

                Workbook wbForCustom = new Workbook(filePath);
                CustomCalculator.CalculateWithCache(wbForCustom);
                object customResult = wbForCustom.Worksheets[0].Cells["D2"].Value;
                Console.WriteLine($"Custom engine result (cell D2): {customResult}");

                // -----------------------------------------------------------------
                // 4. Compare the two results
                // -----------------------------------------------------------------
                bool areEqual = Equals(defaultResult, customResult);
                Console.WriteLine($"Results are {(areEqual ? "identical" : "different")}.");

                // -----------------------------------------------------------------
                // 5. Demonstrate caching: invoke calculation a second time
                // -----------------------------------------------------------------
                // The second call should hit the cache and avoid recomputation.
                CustomCalculator.CalculateWithCache(wbForCustom);
                object cachedResult = wbForCustom.Worksheets[0].Cells["D2"].Value;
                Console.WriteLine($"Result after second calculation (should be cached): {cachedResult}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
            finally
            {
                // Clean up the sample file
                const string filePath = "MaxIfsSample.xlsx";
                if (File.Exists(filePath))
                {
                    try
                    {
                        File.Delete(filePath);
                    }
                    catch
                    {
                        // Ignored – file may be in use or deletion may fail.
                    }
                }
            }
        }
    }
}