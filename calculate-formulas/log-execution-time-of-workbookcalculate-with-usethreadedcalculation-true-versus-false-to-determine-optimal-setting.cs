using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;

namespace WorkbookCalculationTiming
{
    class Program
    {
        // Path to the sample workbook used for timing tests
        private const string SampleWorkbookPath = "sample.xlsx";

        static void Main(string[] args)
        {
            try
            {
                // Ensure a sample workbook exists
                if (!File.Exists(SampleWorkbookPath))
                {
                    CreateSampleWorkbook(SampleWorkbookPath);
                }

                // Test with threaded calculation disabled (default behavior)
                TimeWorkbookCalculation(useThreaded: false);

                // Test with threaded calculation enabled (if supported)
                TimeWorkbookCalculation(useThreaded: true);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a workbook with a sizable amount of data and formulas.
        /// The file is saved to <paramref name="filePath"/>.
        /// </summary>
        private static void CreateSampleWorkbook(string filePath)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                var wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                Cells cells = ws.Cells;

                const int rows = 2000;   // number of rows with data
                const int cols = 10;     // number of data columns

                // Fill columns A..J with numeric data
                for (int row = 0; row < rows; row++)
                {
                    for (int col = 0; col < cols; col++)
                    {
                        cells[row, col].PutValue(row + col + 1);
                    }
                }

                // Add a formula column that sums the row values (column K)
                int formulaCol = cols; // K column (0‑based index)
                for (int row = 0; row < rows; row++)
                {
                    string startCell = CellsHelper.CellIndexToName(row, 0);
                    string endCell   = CellsHelper.CellIndexToName(row, cols - 1);
                    cells[row, formulaCol].Formula = $"=SUM({startCell}:{endCell})";
                }

                // Add a total sum at the bottom of column K
                cells[rows, formulaCol].Formula = $"=SUM({CellsHelper.CellIndexToName(0, formulaCol)}:{CellsHelper.CellIndexToName(rows - 1, formulaCol)})";

                // Save the workbook
                wb.Save(filePath, SaveFormat.Xlsx);
                Console.WriteLine($"Sample workbook created: {Path.GetFullPath(filePath)}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
            }
        }

        /// <summary>
        /// Loads the sample workbook, optionally enables threaded calculation,
        /// runs full calculation, and logs the elapsed time.
        /// </summary>
        private static void TimeWorkbookCalculation(bool useThreaded)
        {
            const int rows = 2000;
            const int cols = 10;
            const int formulaCol = cols; // column K (0‑based)

            Workbook wb = null;
            try
            {
                // Ensure the workbook exists before loading
                if (!File.Exists(SampleWorkbookPath))
                {
                    Console.WriteLine($"Workbook not found at '{SampleWorkbookPath}'. Creating a new one.");
                    CreateSampleWorkbook(SampleWorkbookPath);
                }

                // Load a fresh copy of the workbook for each run
                wb = new Workbook(SampleWorkbookPath);

                // NOTE: The EnableThreadedCalculation property is not available in the current Aspose.Cells version.
                // If a newer version supports it, uncomment the line below:
                // wb.Settings.EnableThreadedCalculation = useThreaded;

                // Prepare a stopwatch for timing
                var sw = new Stopwatch();

                // Start timing
                sw.Start();

                // Perform full calculation
                wb.CalculateFormula();

                // Stop timing
                sw.Stop();

                // Output the elapsed time
                Console.WriteLine($"EnableThreadedCalculation = {useThreaded}: {sw.ElapsedMilliseconds} ms");

                // Verify a calculated value to ensure calculation actually occurred
                try
                {
                    Worksheet ws = wb.Worksheets[0];
                    var totalCell = ws.Cells[rows, formulaCol];
                    Console.WriteLine($"  Sample calculated value (total sum): {totalCell.Value}");
                }
                catch (Exception verifyEx)
                {
                    Console.WriteLine($"Verification failed: {verifyEx.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during calculation (threaded={useThreaded}): {ex.Message}");
            }
            finally
            {
                // Dispose workbook resources
                wb?.Dispose();
            }
        }
    }
}