using System;
using System.IO;
using Aspose.Cells;

namespace ColumnMaxValueFinder
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: ColumnMaxValueFinder <input_excel_file_path>");
                return;
            }

            string inputPath = args[0];

            // Ensure the file exists before attempting to load it
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Use the first worksheet (modify index if a different sheet is required)
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Determine the used range bounds
                int maxRow = cells.MaxDataRow;      // zero‑based index of the last row with data
                int maxCol = cells.MaxDataColumn;   // zero‑based index of the last column with data

                double maxNumericValue = double.MinValue;
                bool numericFound = false;

                // Iterate through each cell in the used range
                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];
                        if (cell == null) continue;

                        // Check for numeric cell type
                        if (cell.Type == CellValueType.IsNumeric)
                        {
                            double value = cell.DoubleValue;
                            if (!numericFound || value > maxNumericValue)
                            {
                                maxNumericValue = value;
                                numericFound = true;
                            }
                        }
                    }
                }

                // Output the result
                if (numericFound)
                {
                    Console.WriteLine($"Maximum numeric value found across all columns: {maxNumericValue}");
                }
                else
                {
                    Console.WriteLine("No numeric values were found in the worksheet.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}