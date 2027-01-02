using System;
using System.Diagnostics;
using Aspose.Cells;

namespace AsposeCellsPerformanceDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Parameters for the test workbook
                const int rowCount = 2000;   // number of data rows
                const int colCount = 20;     // number of data columns

                // Create a workbook with a large number of formulas
                Workbook sourceWorkbook = CreateSampleWorkbook(rowCount, colCount);

                // Clone the workbook for each calculation mode to ensure identical content
                Workbook autoWorkbook = new Workbook();
                autoWorkbook.Copy(sourceWorkbook);

                Workbook manualWorkbook = new Workbook();
                manualWorkbook.Copy(sourceWorkbook);

                // -------------------- Automatic Calculation Mode --------------------
                autoWorkbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Automatic;

                Stopwatch swAuto = Stopwatch.StartNew();
                // This will calculate all formulas in the workbook
                autoWorkbook.CalculateFormula();
                swAuto.Stop();

                Console.WriteLine($"Automatic mode calculation time: {swAuto.ElapsedMilliseconds} ms");

                // -------------------- Manual Calculation Mode --------------------
                manualWorkbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Manual;

                Stopwatch swManual = Stopwatch.StartNew();
                // Even in Manual mode we explicitly invoke CalculateFormula()
                manualWorkbook.CalculateFormula();
                swManual.Stop();

                Console.WriteLine($"Manual mode calculation time: {swManual.ElapsedMilliseconds} ms");

                // Optional: verify that a sample formula produced the same result
                string sampleCell = $"A{rowCount + 2}";
                object autoResult = autoWorkbook.Worksheets[0].Cells[sampleCell].Value;
                object manualResult = manualWorkbook.Worksheets[0].Cells[sampleCell].Value;

                Console.WriteLine($"Sample cell {sampleCell} value (Automatic): {autoResult}");
                Console.WriteLine($"Sample cell {sampleCell} value (Manual):   {manualResult}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a workbook with numeric data and a SUM formula for each row.
        /// Additionally adds a grand‑total formula at the bottom.
        /// </summary>
        /// <param name="rows">Number of data rows.</param>
        /// <param name="cols">Number of data columns.</param>
        /// <returns>A populated Workbook instance.</returns>
        private static Workbook CreateSampleWorkbook(int rows, int cols)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Fill the worksheet with random numbers
            Random rnd = new Random();
            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < cols; c++)
                {
                    cells[r, c].PutValue(rnd.NextDouble() * 1000);
                }

                // Add a SUM formula for the current row in the next column
                string startAddr = CellsHelper.CellIndexToName(r, 0);
                string endAddr = CellsHelper.CellIndexToName(r, cols - 1);
                string formula = $"=SUM({startAddr}:{endAddr})";
                cells[r, cols].Formula = formula;
            }

            // Add a grand‑total formula that sums all row totals
            string firstTotal = CellsHelper.CellIndexToName(0, cols);
            string lastTotal = CellsHelper.CellIndexToName(rows - 1, cols);
            cells[rows, cols].Formula = $"=SUM({firstTotal}:{lastTotal})";

            // Optionally name the sheet for clarity
            ws.Name = "PerformanceTest";

            return wb;
        }
    }
}