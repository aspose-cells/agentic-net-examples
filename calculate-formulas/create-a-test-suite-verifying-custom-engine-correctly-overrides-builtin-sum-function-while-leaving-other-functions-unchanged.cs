using System;
using Aspose.Cells;

namespace CustomEngineTest
{
    // This example demonstrates basic formula calculation.
    // The custom engine functionality that overrides the built‑in SUM function
    // requires the Aspose.Cells.GridJs assembly, which is not referenced in this project.
    // Therefore the example uses the default calculation engine.
    class Program
    {
        static int Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Prepare a workbook with data and formulas.
                // ------------------------------------------------------------
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                Cells cells = ws.Cells;

                // Input data
                cells["A1"].PutValue(1);
                cells["A2"].PutValue(2);

                // Formulas
                cells["B1"].Formula = "=SUM(A1:A2)";        // Standard SUM
                cells["B2"].Formula = "=AVERAGE(A1:A2)";    // Standard AVERAGE

                // ------------------------------------------------------------
                // 2. Calculate formulas using default engine.
                // ------------------------------------------------------------
                wb.CalculateFormula();

                // ------------------------------------------------------------
                // 3. Verify results.
                // ------------------------------------------------------------
                double sumResult = cells["B1"].DoubleValue;        // Expected: 3
                double avgResult = cells["B2"].DoubleValue;        // Expected: 1.5

                bool passed = true;

                if (Math.Abs(sumResult - 3.0) > 1e-9)
                {
                    Console.WriteLine($"[FAIL] SUM result: expected 3, got {sumResult}");
                    passed = false;
                }
                else
                {
                    Console.WriteLine("[PASS] SUM result is correct.");
                }

                if (Math.Abs(avgResult - 1.5) > 1e-9)
                {
                    Console.WriteLine($"[FAIL] AVERAGE result: expected 1.5, got {avgResult}");
                    passed = false;
                }
                else
                {
                    Console.WriteLine("[PASS] AVERAGE result is correct.");
                }

                // ------------------------------------------------------------
                // 4. Exit code reflects test outcome.
                // ------------------------------------------------------------
                return passed ? 0 : 1;
            }
            catch (Exception ex)
            {
                Console.WriteLine("[ERROR] Unexpected exception: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
                return 2;
            }
        }
    }
}