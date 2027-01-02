using System;
using System.IO;
using Aspose.Cells;

namespace MaxDataIterationDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input Excel file. Adjust as needed.
            string inputPath = "input.xlsx";

            // Verify that the input file exists before attempting to load it.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Console.WriteLine($"--- Worksheet: {sheet.Name} ---");

                    // Get the Cells collection.
                    Cells cells = sheet.Cells;

                    // Determine the limits of populated data.
                    int maxRow = cells.MaxDataRow;       // Zero‑based index of the last row containing data.
                    int maxColumn = cells.MaxDataColumn; // Zero‑based index of the last column containing data.

                    // If there is no data, MaxDataRow/MaxDataColumn return -1.
                    if (maxRow < 0 || maxColumn < 0)
                    {
                        Console.WriteLine("No populated cells found in this worksheet.");
                        continue;
                    }

                    // Iterate only over the populated range.
                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxColumn; col++)
                        {
                            try
                            {
                                Cell cell = cells[row, col];

                                // Skip cells that have no value.
                                if (cell.Value == null && string.IsNullOrEmpty(cell.StringValue))
                                    continue;

                                // Retrieve the cell value as a string for display.
                                string value = cell.Value?.ToString() ?? string.Empty;

                                // Output the address and value.
                                Console.WriteLine($"{cell.Name}: {value}");
                            }
                            catch (Exception innerEx)
                            {
                                Console.WriteLine($"Error processing cell [{row}, {col}]: {innerEx.Message}");
                            }
                        }
                    }

                    Console.WriteLine(); // Blank line between worksheets.
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}