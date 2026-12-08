// Title: Benchmarking formula calculation speed: direct cell‑by‑cell evaluation vs workbook calculation chain with Aspose.Cells for .NET
// Common Searches: c# benchmark Aspose.Cells formula calculation time direct evaluation | compare CalculateFormula per cell with Workbook.CalculateFormula performance | measure Excel formula evaluation speed using Aspose.Cells .NET | how long does Aspose.Cells calculation chain take for 5000 rows | performance test of dependent formulas in Aspose.Cells workbook
// Tags: direct cell formula evaluation Aspose.Cells | workbook calculation chain performance Aspose.Cells | benchmark Excel formula calculation .NET | Aspose.Cells CalculateFormula speed test | formula dependency evaluation Aspose.Cells

using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsBenchmark
{
    // The sample creates a workbook with 5,000 rows of numeric data and dependent formulas, then measures and compares the execution time of evaluating those formulas cell‑by‑cell using CalculateFormula on individual cells versus using the workbook‑wide calculation chain (Workbook.CalculateFormula). It outputs the elapsed milliseconds for each method and optionally saves the resulting workbooks.
    class Program
    {
        static void Main(string[] args)
        {
            const int rowCount = 5000; // Number of rows with formulas

            // -------------------------------------------------
            // 1. Build a workbook with data and formulas
            // -------------------------------------------------
            Workbook wbOriginal = new Workbook();
            Worksheet wsOriginal = wbOriginal.Worksheets[0];

            // Fill column A with numeric data
            for (int i = 0; i < rowCount; i++)
            {
                wsOriginal.Cells[i, 0].PutValue(i + 1); // A column
                // B = A * 2
                wsOriginal.Cells[i, 1].Formula = $"=A{i + 1}*2";
                // C = A + B (depends on B)
                wsOriginal.Cells[i, 2].Formula = $"=A{i + 1}+B{i + 1}";
            }

            // -------------------------------------------------
            // 2. Benchmark Direct Evaluation (cell‑by‑cell)
            // -------------------------------------------------
            // Clone the original workbook so that the direct evaluation
            // works on a fresh copy (formulas are still present).
            MemoryStream msClone = new MemoryStream();
            wbOriginal.Save(msClone, SaveFormat.Xlsx);
            msClone.Position = 0;
            Workbook wbDirect = new Workbook(msClone);
            Worksheet wsDirect = wbDirect.Worksheets[0];

            Stopwatch swDirect = new Stopwatch();
            swDirect.Start();

            for (int i = 0; i < rowCount; i++)
            {
                // Evaluate column B first
                Cell cellB = wsDirect.Cells[i, 1];
                object resultB = wsDirect.CalculateFormula(cellB.Formula);
                cellB.PutValue(resultB);

                // Then evaluate column C (now B already has a value)
                Cell cellC = wsDirect.Cells[i, 2];
                object resultC = wsDirect.CalculateFormula(cellC.Formula);
                cellC.PutValue(resultC);
            }

            swDirect.Stop();
            Console.WriteLine($"Direct evaluation time: {swDirect.ElapsedMilliseconds} ms");

            // -------------------------------------------------
            // 3. Benchmark Calculation Chain (Workbook.CalculateFormula)
            // -------------------------------------------------
            // Load a fresh copy again so that formulas are untouched.
            msClone.Position = 0;
            Workbook wbChain = new Workbook(msClone);
            // Ensure the calculation chain is enabled (default is true, but set explicitly)
            wbChain.Settings.FormulaSettings.EnableCalculationChain = true;

            Stopwatch swChain = new Stopwatch();
            swChain.Start();

            // This will calculate all formulas respecting dependencies.
            wbChain.CalculateFormula();

            swChain.Stop();
            Console.WriteLine($"Calculation chain time: {swChain.ElapsedMilliseconds} ms");

            // -------------------------------------------------
            // 4. Optional: Save the results for visual verification
            // -------------------------------------------------
            try
            {
                wbDirect.Save("DirectResult.xlsx", SaveFormat.Xlsx);
                wbChain.Save("ChainResult.xlsx", SaveFormat.Xlsx);
                Console.WriteLine("Result workbooks saved as DirectResult.xlsx and ChainResult.xlsx");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbooks: {ex.Message}");
            }

            // Clean up streams
            msClone.Dispose();
        }
    }
}
