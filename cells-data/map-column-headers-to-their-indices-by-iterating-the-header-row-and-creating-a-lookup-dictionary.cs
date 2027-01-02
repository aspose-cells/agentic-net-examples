using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Determine the input Excel file path.
        string filePath = args.Length > 0 ? args[0] : "input.xlsx";

        if (!File.Exists(filePath))
        {
            Console.WriteLine($"Error: File not found at \"{filePath}\".");
            return;
        }

        try
        {
            // Load the workbook from the specified file.
            Workbook workbook = new Workbook(filePath);

            // Access the first worksheet (index 0).
            Worksheet worksheet = workbook.Worksheets[0];

            // Get the Cells collection of the worksheet.
            Cells cells = worksheet.Cells;

            // Determine the last column that contains data in the header row (row 0).
            int maxColumn = cells.MaxColumn; // zero‑based index

            // Create a lookup dictionary that maps header text to its column index.
            Dictionary<string, int> headerIndexMap = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

            for (int col = 0; col <= maxColumn; col++)
            {
                Cell headerCell = cells[0, col]; // Header row is row 0.
                string headerText = headerCell.StringValue?.Trim();

                if (!string.IsNullOrEmpty(headerText))
                {
                    if (!headerIndexMap.ContainsKey(headerText))
                    {
                        headerIndexMap[headerText] = col;
                    }
                    else
                    {
                        Console.WriteLine($"Warning: Duplicate header \"{headerText}\" found at column {col}. Ignoring this occurrence.");
                    }
                }
            }

            // Output the resulting mapping.
            Console.WriteLine("Header → Column Index (zero‑based) Mapping:");
            foreach (KeyValuePair<string, int> kvp in headerIndexMap)
            {
                // Optional: also display the Excel column name (A, B, …).
                string excelColumnName = CellsHelper.ColumnIndexToName(kvp.Value);
                Console.WriteLine($"{kvp.Key} => {kvp.Value} ({excelColumnName})");
            }

            // -----------------------------------------------------------------
            // Example: Retrieve all values from a column identified by its header.
            // -----------------------------------------------------------------
            string targetHeader = "Price"; // Change as needed.
            if (headerIndexMap.TryGetValue(targetHeader, out int targetColumn))
            {
                Console.WriteLine($"\nValues under header \"{targetHeader}\":");
                int maxRow = cells.MaxRow; // zero‑based index of the last used row.

                // Data rows start after the header row (row 1 onward).
                for (int row = 1; row <= maxRow; row++)
                {
                    Cell dataCell = cells[row, targetColumn];
                    // Using .Value to get the raw object (could be string, double, DateTime, etc.).
                    Console.WriteLine($"Row {row + 1}: {dataCell.Value}");
                }
            }
            else
            {
                Console.WriteLine($"\nHeader \"{targetHeader}\" was not found in the worksheet.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Exception occurred while processing the workbook: {ex.Message}");
        }
    }
}