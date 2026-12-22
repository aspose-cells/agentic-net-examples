using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace DuplicateTextDetector
{
    class Program
    {
        static void Main(string[] args)
        {
            // Load an existing workbook (replace with your actual file path)
            Workbook workbook = new Workbook("input.xlsx");

            // Get the first worksheet (you can change the index or name as needed)
            Worksheet worksheet = workbook.Worksheets[0];

            // Define the column index to check (0 = column A)
            int columnIndex = 0;

            // Dictionary to track occurrences of each text value
            Dictionary<string, List<int>> occurrences = new Dictionary<string, List<int>>(StringComparer.OrdinalIgnoreCase);

            // Iterate through all rows in the used range of the worksheet
            int maxRow = worksheet.Cells.MaxDataRow;
            for (int row = 0; row <= maxRow; row++)
            {
                // Get the cell value as a string
                string cellValue = worksheet.Cells[row, columnIndex].StringValue?.Trim();

                // Skip empty cells
                if (string.IsNullOrEmpty(cellValue))
                    continue;

                // If the value is already in the dictionary, add the current row index
                if (occurrences.ContainsKey(cellValue))
                {
                    occurrences[cellValue].Add(row);
                }
                else
                {
                    // First occurrence: create a new list with the current row index
                    occurrences[cellValue] = new List<int> { row };
                }
            }

            // Output duplicate entries and their row numbers
            Console.WriteLine("Duplicate text entries in column {0}:", GetColumnName(columnIndex));
            bool anyDuplicates = false;
            foreach (var kvp in occurrences)
            {
                if (kvp.Value.Count > 1)
                {
                    anyDuplicates = true;
                    Console.WriteLine($"Value \"{kvp.Key}\" found in rows: {string.Join(", ", kvp.Value)}");
                }
            }

            if (!anyDuplicates)
            {
                Console.WriteLine("No duplicate text entries found.");
            }

            // Optionally, you could write the results back to the workbook or another file here.
        }

        // Helper method to convert a zero‑based column index to Excel column letters (e.g., 0 -> "A")
        static string GetColumnName(int index)
        {
            const string letters = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
            string result = string.Empty;
            int dividend = index + 1;

            while (dividend > 0)
            {
                int modulo = (dividend - 1) % 26;
                result = letters[modulo] + result;
                dividend = (dividend - modulo) / 26;
            }

            return result;
        }
    }
}