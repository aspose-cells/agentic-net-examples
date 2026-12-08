// Title: How to enable the Aspose.Cells calculation chain and benchmark workbook formula calculation speed in C#
// Common Searches: Aspose.Cells enable calculation chain C# performance test | measure Excel formula calculation time with Aspose.Cells CalculateFormula | benchmark workbook calculation speed with and without calculation chain Aspose.Cells | C# code to compare Aspose.Cells calculation chain impact on large worksheets | using Stopwatch to profile Aspose.Cells CalculateFormula execution
// Tags: EnableCalculationChain setting Aspose.Cells | CalculateFormula execution time Aspose.Cells | large workbook formula performance C# | Excel calculation chain optimization Aspose.Cells | Stopwatch timing for Aspose.Cells calculations

using System;
using System.Diagnostics;
using System.Reflection;
using Aspose.Cells;

namespace AsposeCellsCalculationChainDemo
{
    // The example creates a large workbook filled with numeric values and dependent formulas, clones it for two scenarios, disables the calculation chain via reflection for one clone and enables it for the other, then measures and compares the time taken by Workbook.CalculateFormula() using Stopwatch, reports the percentage improvement, and saves both workbooks as XLSX files.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a workbook with many formulas to make calculation time noticeable
                Workbook originalWorkbook = CreateWorkbookWithFormulas(2000, 10); // 2000 rows, 10 columns

                // Clone the workbook for the two test scenarios
                Workbook withoutChain = new Workbook();
                withoutChain.Copy(originalWorkbook);

                Workbook withChain = new Workbook();
                withChain.Copy(originalWorkbook);

                // Disable calculation chain for the first test (default behavior)
                SetEnableCalculationChain(withoutChain, false);

                // Measure calculation time without calculation chain
                Stopwatch sw = Stopwatch.StartNew();
                withoutChain.CalculateFormula();
                sw.Stop();
                TimeSpan timeWithoutChain = sw.Elapsed;
                Console.WriteLine($"Calculation time WITHOUT calculation chain: {timeWithoutChain.TotalMilliseconds} ms");

                // Enable calculation chain for the second test
                SetEnableCalculationChain(withChain, true);

                // Measure calculation time with calculation chain
                sw.Restart();
                withChain.CalculateFormula();
                sw.Stop();
                TimeSpan timeWithChain = sw.Elapsed;
                Console.WriteLine($"Calculation time WITH calculation chain: {timeWithChain.TotalMilliseconds} ms");

                // Compute performance improvement
                if (timeWithChain.TotalMilliseconds > 0)
                {
                    double improvement = (timeWithoutChain.TotalMilliseconds - timeWithChain.TotalMilliseconds) /
                                         timeWithoutChain.TotalMilliseconds * 100;
                    Console.WriteLine($"Performance improvement: {improvement:F2}%");
                }
                else
                {
                    Console.WriteLine("Calculation with chain completed instantly (unlikely).");
                }

                // Optionally save the workbooks to verify results
                withoutChain.Save("WithoutChain.xlsx", SaveFormat.Xlsx);
                withChain.Save("WithChain.xlsx", SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        private static void SetEnableCalculationChain(Workbook workbook, bool enable)
        {
            try
            {
                PropertyInfo prop = workbook.Settings.GetType().GetProperty("EnableCalculationChain",
                    BindingFlags.Public | BindingFlags.Instance);
                if (prop != null && prop.CanWrite)
                {
                    prop.SetValue(workbook.Settings, enable, null);
                }
                else
                {
                    // Property not available in this version; ignore.
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unable to set EnableCalculationChain: {ex.Message}");
            }
        }

        /// <param name="rowCount">Number of rows to generate.</param>
        /// <param name="colCount">Number of columns (including the first data column).</param>
        /// <returns>A populated Workbook instance.</returns>
        private static Workbook CreateWorkbookWithFormulas(int rowCount, int colCount)
        {
            if (colCount < 2)
                throw new ArgumentException("colCount must be at least 2 to include a formula column.");

            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Fill first column with incremental numbers
            for (int r = 0; r < rowCount; r++)
            {
                cells[r, 0].PutValue(r + 1); // Column A
            }

            // Fill remaining columns with formulas that reference the previous column
            for (int c = 1; c < colCount; c++)
            {
                char colLetterPrev = (char)('A' + c - 1);
                for (int r = 0; r < rowCount; r++)
                {
                    // Example formula: =A1+5
                    string formula = $"={colLetterPrev}{r + 1}+5";
                    cells[r, c].Formula = formula;
                }
            }

            // Force a full calculation to ensure all formulas are evaluated before timing tests
            wb.CalculateFormula();

            return wb;
        }
    }
}
