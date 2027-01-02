using System;
using System.IO;
using System.Threading;
using Aspose.Cells;

namespace AsposeCellsCalculationResumeDemo
{
    class Program
    {
        // Number of data rows to generate
        private const int DataRows = 5000;

        // Cell address where the total sum will be placed (computed at runtime)
        private static readonly string SumCellAddress = "B" + (DataRows + 2);

        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook with a large number of formulas.
                // -----------------------------------------------------------------
                Workbook wbFullCalc = CreateWorkbookWithFormulas();

                // -----------------------------------------------------------------
                // 2. Perform uninterrupted calculation and capture the result.
                // -----------------------------------------------------------------
                wbFullCalc.CalculateFormula();
                double expectedSum = GetCellNumericValue(wbFullCalc, SumCellAddress);
                Console.WriteLine($"[Baseline] Calculated sum without pause: {expectedSum}");

                // -----------------------------------------------------------------
                // 3. Create an identical workbook for the paused‑resume scenario.
                // -----------------------------------------------------------------
                Workbook wbPaused = CreateWorkbookWithFormulas();

                // -----------------------------------------------------------------
                // 4. Simulate a pause‑resume calculation.
                // -----------------------------------------------------------------
                Console.WriteLine("[Paused] Simulating pause before calculation...");
                Thread.Sleep(200); // Simulate work before calculation starts

                // Simulate a pause (no actual API support for pause/resume in this version)
                Console.WriteLine("[Paused] Pausing calculation (simulated)...");
                Thread.Sleep(500); // Simulated pause duration

                Console.WriteLine("[Resumed] Resuming calculation (simulated)...");
                wbPaused.CalculateFormula(); // Perform the calculation after the simulated pause

                // -----------------------------------------------------------------
                // 5. Retrieve the result after resume and compare.
                // -----------------------------------------------------------------
                double resumedSum = GetCellNumericValue(wbPaused, SumCellAddress);
                Console.WriteLine($"[Resumed] Calculated sum after pause/resume: {resumedSum}");

                // Verify that both results match.
                if (Math.Abs(expectedSum - resumedSum) < 1e-9)
                {
                    Console.WriteLine("SUCCESS: Results match the uninterrupted calculation.");
                }
                else
                {
                    Console.WriteLine("FAILURE: Results differ!");
                    Console.WriteLine($"Baseline: {expectedSum}, After Resume: {resumedSum}");
                }

                // Optional: Save both workbooks for manual inspection.
                wbFullCalc.Save("BaselineResult.xlsx", SaveFormat.Xlsx);
                wbPaused.Save("PausedResumeResult.xlsx", SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }

        /// <summary>
        /// Creates a new workbook, fills it with random numeric data in column A,
        /// and adds a SUM formula in column B that totals the entire column A.
        /// </summary>
        private static Workbook CreateWorkbookWithFormulas()
        {
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            Random rnd = new Random();

            // Populate column A with random numbers.
            for (int row = 0; row < DataRows; row++)
            {
                cells[row, 0].PutValue(rnd.NextDouble() * 1000);
            }

            // Insert the SUM formula just below the data range.
            string sumFormula = $"=SUM(A1:A{DataRows})";
            cells[DataRows + 1, 1].Formula = sumFormula; // B{DataRows+2}
            return workbook;
        }

        /// <summary>
        /// Retrieves a numeric value from the specified cell address.
        /// Throws if the cell does not contain a numeric value.
        /// </summary>
        private static double GetCellNumericValue(Workbook workbook, string address)
        {
            Worksheet sheet = workbook.Worksheets[0];
            Cell cell = sheet.Cells[address];
            if (cell.Value == null)
                throw new InvalidOperationException($"Cell {address} is empty.");

            if (cell.Value is double d)
                return d;

            // Attempt conversion for other numeric types.
            if (double.TryParse(cell.Value.ToString(), out double parsed))
                return parsed;

            throw new InvalidOperationException($"Cell {address} does not contain a numeric value.");
        }
    }
}