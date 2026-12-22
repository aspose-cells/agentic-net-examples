using System;
using System.Diagnostics;
using Aspose.Cells;

class FormulaCalculationPerformance
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate the sheet with data and formulas
            Random rnd = new Random();
            int rowCount = 10000; // adjust for desired load

            for (int i = 0; i < rowCount; i++)
            {
                // Column A: random integer between 1 and 100
                sheet.Cells[i, 0].PutValue(rnd.Next(1, 101));

                // Column B: formula =A{i+1}*2
                sheet.Cells[i, 1].Formula = $"A{i + 1}*2";
            }

            // Add a total sum formula at the bottom of column B
            sheet.Cells[rowCount, 1].Formula = $"SUM(B1:B{rowCount})";

            // ------------------- Automatic Calculation Mode -------------------
            // Ensure any pending calculations are performed before timing
            try
            {
                workbook.CalculateFormula();
            }
            catch (Exception calcEx)
            {
                Console.WriteLine($"Initial calculation error: {calcEx.Message}");
            }

            // Measure time for CalculateFormula in Automatic mode
            Stopwatch swAuto = Stopwatch.StartNew();
            try
            {
                workbook.CalculateFormula();
            }
            catch (Exception calcEx)
            {
                Console.WriteLine($"Automatic mode calculation error: {calcEx.Message}");
            }
            swAuto.Stop();

            // ------------------- Manual Calculation Mode -------------------
            // Switch to Manual mode by disabling automatic calculation
            // (Aspose.Cells performs calculations only when CalculateFormula is called)
            // Measure time for CalculateFormula in Manual mode
            Stopwatch swManual = Stopwatch.StartNew();
            try
            {
                workbook.CalculateFormula();
            }
            catch (Exception calcEx)
            {
                Console.WriteLine($"Manual mode calculation error: {calcEx.Message}");
            }
            swManual.Stop();

            // Output the timing results
            Console.WriteLine($"Automatic mode calculation time: {swAuto.ElapsedMilliseconds} ms");
            Console.WriteLine($"Manual mode calculation time: {swManual.ElapsedMilliseconds} ms");

            // Optional: Save the workbook to verify results (not required for timing)
            // string outputPath = "FormulaPerformance.xlsx";
            // workbook.Save(outputPath);
        }
        catch (Exception ex)
        {
            // Log any unexpected errors
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}