using System;
using System.IO;
using Aspose.Cells;

namespace TrimCellWhitespace
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths.
            // Ensure that the input file exists in the same directory as the executable or provide a full path.
            string inputFile = "input.xlsx";
            string outputFile = "output_trimmed.xlsx";

            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file \"{inputFile}\" was not found.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputFile);
                int totalTrimmed = 0;

                // Iterate through each worksheet.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Get the Cells collection for the current worksheet.
                    Cells cells = sheet.Cells;

                    // Iterate through all used cells to avoid scanning the entire grid.
                    // Using the MaxDataRow and MaxDataColumn properties limits the loop to the actual data range.
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];

                            // Process only cells that contain a string value.
                            if (cell.Type == CellValueType.IsString)
                            {
                                string original = cell.StringValue;

                                // Guard against null (should not happen for IsString, but be safe).
                                if (!string.IsNullOrEmpty(original))
                                {
                                    // Detect leading or trailing whitespace.
                                    if (original.StartsWith(" ", StringComparison.Ordinal) ||
                                        original.EndsWith(" ", StringComparison.Ordinal))
                                    {
                                        string trimmed = original.Trim();

                                        // Update the cell only if the trimmed value differs.
                                        if (!original.Equals(trimmed, StringComparison.Ordinal))
                                        {
                                            cell.PutValue(trimmed);
                                            totalTrimmed++;
                                        }
                                    }
                                }
                            }
                        }
                    }
                }

                // Save the modified workbook.
                workbook.Save(outputFile);
                Console.WriteLine($"Processing complete. Trimmed whitespace in {totalTrimmed} cell(s).");
                Console.WriteLine($"Trimmed workbook saved as \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}