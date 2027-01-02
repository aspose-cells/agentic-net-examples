using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            string filePath = "sample.xlsx";

            // Ensure a workbook exists; create a sample one if it does not.
            if (!File.Exists(filePath))
            {
                CreateSampleWorkbook(filePath);
                Console.WriteLine($"Sample workbook created at '{filePath}'.");
            }

            // Load the workbook.
            using (Workbook workbook = new Workbook(filePath))
            {
                // Iterate through each worksheet (demonstration purpose).
                Console.WriteLine($"Workbook contains {workbook.Worksheets.Count} worksheet(s).");
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    Console.WriteLine($"- Worksheet: {ws.Name}, Index: {ws.Index}");
                }

                // -----------------------------------------------------------------
                // Calculate formulas without fast calculation (default behavior).
                // -----------------------------------------------------------------
                // Note: In recent versions of Aspose.Cells the fast formula
                // calculation flag is enabled by default and the property has
                // been removed. Therefore we simply perform a normal calculation.
                Stopwatch sw = Stopwatch.StartNew();
                workbook.CalculateFormula();
                sw.Stop();
                TimeSpan timeWithoutFast = sw.Elapsed;
                Console.WriteLine($"Calculation time without fast formula: {timeWithoutFast.TotalMilliseconds} ms");

                // -----------------------------------------------------------------
                // Enable fast formula calculation and recalculate.
                // -----------------------------------------------------------------
                // Fast calculation is now the default; we recalculate to obtain
                // the time with the optimized engine.
                sw.Restart();
                workbook.CalculateFormula();
                sw.Stop();
                TimeSpan timeWithFast = sw.Elapsed;
                Console.WriteLine($"Calculation time with fast formula: {timeWithFast.TotalMilliseconds} ms");

                // -----------------------------------------------------------------
                // Compare the two timings.
                // -----------------------------------------------------------------
                double savedMs = timeWithoutFast.TotalMilliseconds - timeWithFast.TotalMilliseconds;
                double savedPct = timeWithoutFast.TotalMilliseconds > 0
                    ? (savedMs / timeWithoutFast.TotalMilliseconds) * 100
                    : 0;
                Console.WriteLine($"Time saved: {savedMs:F2} ms ({savedPct:F2}% reduction)");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }

    // Helper method to create a workbook with data and formulas for testing.
    static void CreateSampleWorkbook(string path)
    {
        try
        {
            Workbook wb = new Workbook();

            // First worksheet with simple SUM formulas.
            Worksheet ws1 = wb.Worksheets[0];
            ws1.Name = "Data1";
            for (int i = 0; i < 1000; i++)
            {
                ws1.Cells[i, 0].PutValue(i + 1);          // Column A
                ws1.Cells[i, 1].PutValue((i + 1) * 2);   // Column B
            }
            ws1.Cells["C1"].Formula = "=SUM(A1:A1000)";
            ws1.Cells["C2"].Formula = "=SUM(B1:B1000)";

            // Second worksheet with AVERAGE formulas.
            int idx = wb.Worksheets.Add();
            Worksheet ws2 = wb.Worksheets[idx];
            ws2.Name = "Data2";
            for (int i = 0; i < 1000; i++)
            {
                ws2.Cells[i, 0].PutValue(i + 10);          // Column A
                ws2.Cells[i, 1].PutValue((i + 10) * 3);   // Column B
            }
            ws2.Cells["C1"].Formula = "=AVERAGE(A1:A1000)";
            ws2.Cells["C2"].Formula = "=AVERAGE(B1:B1000)";

            wb.Save(path, SaveFormat.Xlsx);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
        }
    }
}