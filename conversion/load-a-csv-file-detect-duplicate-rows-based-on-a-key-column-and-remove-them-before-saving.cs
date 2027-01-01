using System;
using System.Collections.Generic;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Path to the source CSV file
        string inputPath = "input.csv";
        // Path to the destination CSV file after duplicate removal
        string outputPath = "output.csv";

        // Load the CSV file into a workbook
        Workbook workbook = new Workbook(inputPath);
        // Get the first worksheet (CSV files are loaded as a single sheet)
        Worksheet sheet = workbook.Worksheets[0];
        Cells cells = sheet.Cells;

        // Define the zero‑based index of the key column used to detect duplicates
        int keyColumnIndex = 0; // change as needed

        // Store seen key values
        HashSet<string> seenKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        // List to hold row indices that are duplicates
        List<int> duplicateRowIndices = new List<int>();

        // Iterate through all used rows
        int maxRow = cells.MaxDataRow;
        for (int row = 0; row <= maxRow; row++)
        {
            // Get the key cell value as string
            string key = cells[row, keyColumnIndex].StringValue?.Trim() ?? string.Empty;

            // If the key is empty, treat it as unique (or adjust logic as required)
            if (string.IsNullOrEmpty(key))
                continue;

            // Check if the key has been seen before
            if (seenKeys.Contains(key))
            {
                // Mark this row for deletion
                duplicateRowIndices.Add(row);
            }
            else
            {
                // Record the key as seen
                seenKeys.Add(key);
            }
        }

        // Delete duplicate rows starting from the bottom to preserve indices
        for (int i = duplicateRowIndices.Count - 1; i >= 0; i--)
        {
            int rowIndex = duplicateRowIndices[i];
            sheet.Cells.DeleteRow(rowIndex);
        }

        // Save the cleaned data back to a CSV file
        workbook.Save(outputPath, SaveFormat.CSV);
    }
}