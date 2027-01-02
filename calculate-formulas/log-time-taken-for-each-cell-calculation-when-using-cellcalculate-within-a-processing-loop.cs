using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;

namespace CellCalculationTiming
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input workbook (replace with an actual file if needed)
            string inputPath = "InputWithFormulas.xlsx";
            // Path to the output workbook after calculations
            string outputPath = "CalculatedOutput.xlsx";

            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file '{inputPath}' not found.");
                return;
            }

            // Load the workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook '{inputPath}'. Exception: {ex.Message}");
                return;
            }

            // Get the first worksheet (you can iterate over all worksheets if required)
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Determine the used range to limit the loop
            int maxRow = cells.MaxDataRow;
            int maxColumn = cells.MaxDataColumn;

            Console.WriteLine($"Starting cell-by-cell calculation for range A1:{CellIndexToName(maxRow, maxColumn)}");
            Console.WriteLine();

            // Reuse a single CalculationOptions instance for all cells
            CalculationOptions calcOptions = new CalculationOptions();

            // Loop through each cell in the used range
            for (int row = 0; row <= maxRow; row++)
            {
                for (int col = 0; col <= maxColumn; col++)
                {
                    Cell cell = cells[row, col];

                    // Only calculate cells that contain a formula
                    if (!string.IsNullOrEmpty(cell.Formula))
                    {
                        Stopwatch sw = Stopwatch.StartNew();
                        try
                        {
                            // Calculate the cell using the options (void method)
                            cell.Calculate(calcOptions);
                            sw.Stop();

                            // Retrieve the calculated value
                            object result = cell.Value;

                            Console.WriteLine($"Cell {cell.Name} calculated. Result: {result ?? "null"} | Time: {sw.Elapsed.TotalMilliseconds:F3} ms");
                        }
                        catch (Exception calcEx)
                        {
                            sw.Stop();
                            Console.WriteLine($"Cell {cell.Name} calculation failed after {sw.Elapsed.TotalMilliseconds:F3} ms. Exception: {calcEx.Message}");
                        }
                    }
                }
            }

            // Save the workbook with calculated values
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine();
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception saveEx)
            {
                Console.WriteLine($"Failed to save workbook. Exception: {saveEx.Message}");
            }
        }

        /// <summary>
        /// Converts zero‑based row and column indexes to an Excel cell name (e.g., 0,0 => A1).
        /// </summary>
        private static string CellIndexToName(int row, int column)
        {
            // Convert column index to letters
            string colName = "";
            int dividend = column + 1;
            while (dividend > 0)
            {
                int modulo = (dividend - 1) % 26;
                colName = Convert.ToChar(65 + modulo) + colName;
                dividend = (dividend - modulo) / 26;
            }

            // Row index is zero‑based, Excel rows start at 1
            return $"{colName}{row + 1}";
        }
    }
}