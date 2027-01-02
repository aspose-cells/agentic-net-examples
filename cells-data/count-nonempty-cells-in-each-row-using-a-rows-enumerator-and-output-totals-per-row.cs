using System;
using System.IO;
using Aspose.Cells;

namespace CountNonEmptyCellsPerRow
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input Excel file.
            // Change this path to point to an existing workbook on your machine.
            string inputPath = "input.xlsx";

            // Verify that the file exists before attempting to load it.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" was not found.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Use the first worksheet in the workbook.
                Worksheet worksheet = workbook.Worksheets[0];

                // Iterate through each row using the Rows enumerator.
                foreach (Row row in worksheet.Cells.Rows)
                {
                    int nonEmptyCellCount = 0;

                    // Enumerate cells in the current row.
                    foreach (Cell cell in row)
                    {
                        // A cell is considered non‑empty if its Value is not null.
                        // This works for all data types (numeric, string, date, etc.).
                        if (cell.Value != null)
                        {
                            nonEmptyCellCount++;
                        }
                    }

                    // Output the result for the current row.
                    // Row.Index is zero‑based; adding 1 makes the output more user‑friendly.
                    Console.WriteLine($"Row {row.Index + 1}: {nonEmptyCellCount} non‑empty cell(s)");
                }
            }
            catch (Exception ex)
            {
                // Any exception (e.g., corrupted file, unsupported format) is reported to the console.
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}