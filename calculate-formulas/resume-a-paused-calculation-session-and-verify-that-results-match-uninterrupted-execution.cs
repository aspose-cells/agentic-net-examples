// Title: Resume a paused calculation session and verify identical results with uninterrupted execution using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# resume calculation after changing cell values | How to verify that CalculateFormula returns the same result after a paused session in .NET | Compare SUM formula results between baseline and resumed workbook using Aspose.Cells | C# example for pausing and resuming formula calculation with Aspose.Cells | Check consistency of workbook calculation after data updates in Aspose.Cells | Save and compare baseline and resumed calculation results in Excel files with Aspose.Cells
// Tags: resume calculation Aspose.Cells | calculate formula after data changes | compare workbook calculation results | baseline vs resumed calculation verification | save workbook as xlsx Aspose.Cells | C# formula consistency check Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsCalculationResumeDemo
{
    // The sample creates two workbooks, runs an uninterrupted calculation as a baseline, then simulates a paused session by modifying cell values before calling CalculateFormula. It captures both results, compares them for equality, and saves the workbooks as XLSX files for visual inspection.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Prepare data that will be used for both scenarios
                // ------------------------------------------------------------
                string[] data = { "10", "20", "30" };
                string formula = "=SUM(A1:A3)";

                // ------------------------------------------------------------
                // 2. Uninterrupted calculation (baseline)
                // ------------------------------------------------------------
                Workbook wbBaseline = new Workbook();
                Worksheet wsBaseline = wbBaseline.Worksheets[0];

                // Fill cells A1:A3
                for (int i = 0; i < data.Length; i++)
                {
                    wsBaseline.Cells[$"A{i + 1}"].PutValue(data[i]);
                }

                // Set formula in B1
                wsBaseline.Cells["B1"].Formula = formula;

                // Perform full calculation
                wbBaseline.CalculateFormula();

                // Capture result
                object baselineResult = wsBaseline.Cells["B1"].Value;
                Console.WriteLine($"Baseline calculation result (B1): {baselineResult}");

                // ------------------------------------------------------------
                // 3. Paused calculation session (simulated)
                // ------------------------------------------------------------
                Workbook wbPaused = new Workbook();
                Worksheet wsPaused = wbPaused.Worksheets[0];

                // Fill cells A1:A3 with the same initial data
                for (int i = 0; i < data.Length; i++)
                {
                    wsPaused.Cells[$"A{i + 1}"].PutValue(data[i]);
                }

                // Set the same formula
                wsPaused.Cells["B1"].Formula = formula;

                // ------------------------------------------------------------
                // 4. Simulate data modifications while "paused"
                // ------------------------------------------------------------
                wsPaused.Cells["A1"].PutValue(15);
                wsPaused.Cells["A2"].PutValue(25);
                wsPaused.Cells["A3"].PutValue(35);

                // ------------------------------------------------------------
                // 5. Resume calculation (perform full calculation)
                // ------------------------------------------------------------
                wbPaused.CalculateFormula();

                // Capture result
                object pausedResult = wsPaused.Cells["B1"].Value;
                Console.WriteLine($"Paused‑then‑resumed calculation result (B1): {pausedResult}");

                // ------------------------------------------------------------
                // 6. Verify that both results match
                // ------------------------------------------------------------
                bool resultsMatch = Equals(baselineResult, pausedResult);
                Console.WriteLine($"Results match: {resultsMatch}");

                if (!resultsMatch)
                {
                    Console.WriteLine("ERROR: The resumed calculation did not produce the same result as the uninterrupted calculation.");
                }
                else
                {
                    Console.WriteLine("SUCCESS: The resumed calculation produced identical results.");
                }

                // ------------------------------------------------------------
                // 7. Optional: Save both workbooks for visual inspection
                // ------------------------------------------------------------
                try
                {
                    wbBaseline.Save("BaselineResult.xlsx", SaveFormat.Xlsx);
                    wbPaused.Save("PausedResult.xlsx", SaveFormat.Xlsx);
                    Console.WriteLine("Workbooks saved as 'BaselineResult.xlsx' and 'PausedResult.xlsx'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save workbooks: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}
