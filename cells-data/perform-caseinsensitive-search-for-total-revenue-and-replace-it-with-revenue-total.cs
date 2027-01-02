using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsReplaceExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths.
            // Adjust these paths as needed for your environment.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // The text to search for (case‑insensitive) and its replacement.
                string searchText = "total revenue";
                string replaceText = "Revenue Total";

                // Iterate through all worksheets.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;

                    // Determine the used range to limit iteration.
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];

                            // Process only string cells or cells that contain a formula.
                            if (cell.Type == CellValueType.IsString || cell.IsFormula)
                            {
                                string cellText = cell.StringValue;

                                if (!string.IsNullOrEmpty(cellText) &&
                                    cellText.IndexOf(searchText, StringComparison.OrdinalIgnoreCase) >= 0)
                                {
                                    // Replace all occurrences of the search text with the replacement text.
                                    string newText = ReplaceCaseInsensitive(cellText, searchText, replaceText);
                                    cell.PutValue(newText);
                                    Console.WriteLine($"Replaced text in sheet \"{sheet.Name}\" at {cell.Name}");
                                }
                            }
                        }
                    }
                }

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Processing complete. Modified file saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Performs a case‑insensitive replacement of a substring within a string.
        /// </summary>
        /// <param name="input">Original string.</param>
        /// <param name="search">Substring to search for (case‑insensitive).</param>
        /// <param name="replacement">Replacement string.</param>
        /// <returns>String with replacements applied.</returns>
        private static string ReplaceCaseInsensitive(string input, string search, string replacement)
        {
            // Use StringComparison for case‑insensitive search.
            int index = input.IndexOf(search, StringComparison.OrdinalIgnoreCase);
            if (index < 0)
                return input; // No match found.

            // Build the result using a loop to replace all occurrences.
            System.Text.StringBuilder result = new System.Text.StringBuilder();
            int lastPos = 0;
            while (index >= 0)
            {
                result.Append(input, lastPos, index - lastPos);
                result.Append(replacement);
                lastPos = index + search.Length;
                index = input.IndexOf(search, lastPos, StringComparison.OrdinalIgnoreCase);
            }
            result.Append(input, lastPos, input.Length - lastPos);
            return result.ToString();
        }
    }
}