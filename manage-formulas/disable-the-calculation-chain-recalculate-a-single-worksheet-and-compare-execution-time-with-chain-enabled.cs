// Title: Benchmark disabling the calculation chain versus full workbook recalculation with Aspose.Cells for .NET
// Common Searches: Aspose.Cells .NET calculate formula without calculation chain performance test | How to recalculate only a single worksheet in Aspose.Cells and measure execution time | Disable calculation chain in Aspose.Cells to speed up formula evaluation | Compare workbook.CalculateFormula timing with and without calculation chain in C# | Worksheet.CalculateFormula recursive false example for Aspose.Cells | Benchmark impact of calculation chain on Excel formula processing using Aspose.Cells
// Tags: disable calculation chain Aspose.Cells | single worksheet formula recalculation .NET | Aspose.Cells CalculateFormula performance benchmark | worksheet.CalculateFormula recursive false | Excel formula evaluation timing Aspose.Cells

using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCalculationChainDemo
{
    // The sample program creates or loads a workbook containing thousands of formulas, measures the time required to recalculate the entire workbook (which rebuilds the calculation chain), then disables the chain by calling Worksheet.CalculateFormula with the recursive flag set to false to recalculate only the first worksheet, records the execution time, displays a few evaluated cell values for verification, and saves the result to an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Load or create a workbook with a sizable amount of formulas.
                // -----------------------------------------------------------------
                Workbook workbook;
                if (args.Length > 0 && File.Exists(args[0]))
                {
                    Console.WriteLine($"Loading workbook from \"{args[0]}\"...");
                    workbook = new Workbook(args[0]);
                }
                else
                {
                    Console.WriteLine("No input file supplied or file not found. Creating a sample workbook...");
                    workbook = CreateSampleWorkbook(2000, 50); // 2000 rows, 50 columns of formulas
                }

                // -----------------------------------------------------------------
                // 2. Recalculate with the default calculation chain (enabled).
                // -----------------------------------------------------------------
                Console.WriteLine("\n--- Recalculation WITH calculation chain (default) ---");
                Stopwatch swChain = Stopwatch.StartNew();

                // Full workbook calculation – this also rebuilds the calculation chain.
                workbook.CalculateFormula();

                swChain.Stop();
                Console.WriteLine($"Time taken (chain enabled): {swChain.ElapsedMilliseconds} ms");

                // -----------------------------------------------------------------
                // 3. Recalculate a single worksheet without using the calculation chain.
                // -----------------------------------------------------------------
                Console.WriteLine("\n--- Recalculation WITHOUT calculation chain (single sheet) ---");
                // Choose the first worksheet for the demo.
                Worksheet sheet = workbook.Worksheets[0];

                // Prepare calculation options (default options are fine).
                CalculationOptions calcOptions = new CalculationOptions();

                // Measure time for recalculating only this worksheet.
                Stopwatch swNoChain = Stopwatch.StartNew();

                // 'recursive' = false → only this worksheet is processed.
                sheet.CalculateFormula(calcOptions, false);

                swNoChain.Stop();
                Console.WriteLine($"Time taken (single sheet, chain disabled): {swNoChain.ElapsedMilliseconds} ms");

                // -----------------------------------------------------------------
                // 4. Output a quick verification that formulas were evaluated.
                // -----------------------------------------------------------------
                Console.WriteLine("\nVerification (first 5 rows of column A):");
                int rowsToShow = Math.Min(5, sheet.Cells.MaxDataRow + 1);
                for (int i = 0; i < rowsToShow; i++)
                {
                    Console.WriteLine($"A{i + 1} = {sheet.Cells[i, 0].StringValue}");
                }

                // -----------------------------------------------------------------
                // 5. Optionally save the workbook to see the results.
                // -----------------------------------------------------------------
                string outPath = "CalculationChainResult.xlsx";
                try
                {
                    workbook.Save(outPath, SaveFormat.Xlsx);
                    Console.WriteLine($"\nWorkbook saved to \"{outPath}\".");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine($"Failed to save workbook: {saveEx.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="rowCount">Number of rows to generate.</param>
        /// <param name="colCount">Number of formula columns (starting from column B).</param>
        /// <returns>A populated Workbook instance.</returns>
        private static Workbook CreateSampleWorkbook(int rowCount, int colCount)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Fill column A with incremental numbers.
            for (int r = 0; r < rowCount; r++)
            {
                cells[r, 0].PutValue(r + 1); // A column
            }

            // Fill other columns with formulas like =A1+2, =A1+3, ...
            for (int c = 1; c <= colCount; c++)
            {
                for (int r = 0; r < rowCount; r++)
                {
                    string formula = $"=A{r + 1}+{c}";
                    cells[r, c].Formula = formula;
                }
            }

            // Force a full calculation so the workbook has a valid calculation chain initially.
            wb.CalculateFormula();

            return wb;
        }
    }
}
