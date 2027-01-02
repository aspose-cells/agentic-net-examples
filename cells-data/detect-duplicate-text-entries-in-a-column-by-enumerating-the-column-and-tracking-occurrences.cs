using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace DuplicateTextDetector
{
    class Program
    {
        /// <summary>
        /// Detects duplicate text entries in a specified column of an Excel worksheet.
        /// The program enumerates the column, tracks occurrences, and reports duplicates.
        /// </summary>
        /// <param name="args">
        /// args[0] (optional) – Path to the input Excel file.
        /// args[1] (optional) – Column letter to inspect (e.g., "A"). Defaults to "A".
        /// </param>
        static void Main(string[] args)
        {
            // Determine input file path
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found.");
                return;
            }

            // Determine column to scan (default is column A)
            string columnLetter = args.Length > 1 ? args[1].ToUpperInvariant() : "A";

            // Validate column letter
            if (string.IsNullOrWhiteSpace(columnLetter) || columnLetter.Length > 3)
            {
                Console.WriteLine("Invalid column letter specified.");
                return;
            }

            // Convert column letter to zero‑based index (A -> 0, B -> 1, ... AA -> 26, etc.)
            int columnIndex = ColumnLetterToIndex(columnLetter);
            if (columnIndex < 0)
            {
                Console.WriteLine($"Unable to parse column letter \"{columnLetter}\".");
                return;
            }

            try
            {
                // Load workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0]; // Use the first worksheet
                Cells cells = worksheet.Cells;

                // Determine the last row that contains data in the target column
                int maxRow = cells.MaxDataRow; // Zero‑based index of the last row with any data

                // Dictionary to track occurrences of each text value (case‑insensitive)
                var occurrenceMap = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

                // Enumerate the column
                for (int row = 0; row <= maxRow; row++)
                {
                    Cell cell = cells[row, columnIndex];
                    if (cell == null)
                        continue; // Safety check

                    // Skip cells that are empty (null value)
                    if (cell.Type == CellValueType.IsNull)
                        continue;

                    // Retrieve the cell's string representation
                    string text = cell.StringValue?.Trim();
                    if (string.IsNullOrEmpty(text))
                        continue; // Skip cells that appear empty after trimming

                    // Update occurrence count
                    if (occurrenceMap.ContainsKey(text))
                        occurrenceMap[text]++;
                    else
                        occurrenceMap[text] = 1;
                }

                // Report duplicates
                bool duplicatesFound = false;
                Console.WriteLine($"Duplicate detection results for column \"{columnLetter}\" in file \"{inputPath}\":");
                foreach (var kvp in occurrenceMap)
                {
                    if (kvp.Value > 1)
                    {
                        duplicatesFound = true;
                        Console.WriteLine($"  Value \"{kvp.Key}\" occurs {kvp.Value} times.");
                    }
                }

                if (!duplicatesFound)
                {
                    Console.WriteLine("  No duplicate text entries were found.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Converts an Excel column letter (e.g., "A", "Z", "AA") to a zero‑based column index.
        /// Returns -1 if the input is not a valid column identifier.
        /// </summary>
        /// <param name="columnLetter">The column letter to convert.</param>
        /// <returns>Zero‑based column index or -1 on failure.</returns>
        private static int ColumnLetterToIndex(string columnLetter)
        {
            if (string.IsNullOrEmpty(columnLetter))
                return -1;

            int index = 0;
            foreach (char ch in columnLetter)
            {
                if (ch < 'A' || ch > 'Z')
                    return -1; // Invalid character

                // Excel columns are base‑26 but without a zero digit
                index = index * 26 + (ch - 'A' + 1);
            }

            // Convert to zero‑based
            return index - 1;
        }
    }
}