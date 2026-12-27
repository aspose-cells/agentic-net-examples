using System;
using System.IO;
using Aspose.Cells;

namespace MovingAverageExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                // Ensure the input file exists; if not, create a sample workbook
                if (!File.Exists(inputPath))
                {
                    CreateSampleWorkbook(inputPath);
                    Console.WriteLine($"Sample input file created at '{Path.GetFullPath(inputPath)}'.");
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook '{inputPath}' loaded successfully.");

                // Process each worksheet (you can limit to the first one if desired)
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;

                    // Determine the last row and column that contain data
                    int maxDataRow = cells.MaxDataRow;      // zero‑based index of the last row with data
                    int maxDataColumn = cells.MaxDataColumn; // zero‑based index of the last column with data

                    Console.WriteLine($"Processing sheet '{sheet.Name}': MaxDataRow={maxDataRow}, MaxDataColumn={maxDataColumn}");

                    // Apply moving average formula with a window of 10 rows for each column
                    // The first 9 rows (indices 0‑8) cannot have a full window, so we start at row index 9
                    for (int col = 0; col <= maxDataColumn; col++)
                    {
                        // Convert column index to column letter (A, B, …, AA, AB, …)
                        string colLetter = CellsHelper.ColumnIndexToName(col);

                        for (int row = 9; row <= maxDataRow; row++)
                        {
                            // Build the AVERAGE formula: =AVERAGE(A1:A10) etc.
                            // Start row for the window is (row - 9) + 1 because Excel rows are 1‑based
                            int startRowNumber = row - 9 + 1;
                            int endRowNumber = row + 1; // current row in 1‑based numbering

                            string formula = $"=AVERAGE({colLetter}{startRowNumber}:{colLetter}{endRowNumber})";

                            // Set the formula in the cell
                            cells[row, col].Formula = formula;
                        }
                    }

                    // Recalculate all formulas in the workbook
                    workbook.CalculateFormula();
                    Console.WriteLine($"Formulas calculated for sheet '{sheet.Name}'.");
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook with moving averages saved to '{Path.GetFullPath(outputPath)}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a sample workbook with random numeric data for demonstration purposes.
        /// </summary>
        /// <param name="filePath">The file path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string filePath)
        {
            // Create a new workbook with one worksheet
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Populate 20 rows and 5 columns with random numbers
            Random rnd = new Random();
            int rows = 20;
            int columns = 5;

            for (int row = 0; row < rows; row++)
            {
                for (int col = 0; col < columns; col++)
                {
                    double value = Math.Round(rnd.NextDouble() * 100, 2);
                    cells[row, col].PutValue(value);
                }
            }

            // Save the sample workbook
            wb.Save(filePath);
        }
    }
}