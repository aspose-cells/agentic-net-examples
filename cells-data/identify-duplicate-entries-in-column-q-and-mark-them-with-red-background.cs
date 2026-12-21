// Title: Mark duplicate entries in column Q of an Excel file with a red background using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells highlight duplicate cells in a specific column with red fill | How to apply red background to repeated values in column Q using Aspose.Cells .NET | Aspose.Cells code to find and style duplicate rows in an Excel worksheet | Mark duplicate values in an Excel column with Aspose.Cells and C# | Detect duplicate strings in column Q and color them red with Aspose.Cells
// Tags: duplicate detection in Excel column with Aspose.Cells | red background style for duplicate cells Aspose.Cells | Aspose.Cells C# highlight repeated values | column Q duplicate marking Aspose.Cells | dictionary based duplicate tracking Aspose.Cells .NET

using System;
using System.Collections.Generic;
using System.IO;
using System.Drawing;
using Aspose.Cells;

namespace DuplicateMarker
{
    // The example loads an input.xlsx workbook, scans column Q (index 16) for non‑empty strings, uses a case‑insensitive dictionary to collect rows for each value, creates a solid red fill style, applies the style to every cell that appears more than once, saves the workbook as output.xlsx, and reports the total number of highlighted duplicates.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                // Assume we work with the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Column Q is the 17th column (zero‑based index 16)
                const int targetColumnIndex = 16;

                // Dictionary to store cell values and the list of row indexes where they appear
                Dictionary<string, List<int>> valueRowsMap = new Dictionary<string, List<int>>(StringComparer.OrdinalIgnoreCase);

                // Determine the used range to limit the iteration
                int maxRow = cells.MaxDataRow;

                // First pass: collect values
                for (int row = 0; row <= maxRow; row++)
                {
                    Cell cell = cells[row, targetColumnIndex];
                    // Treat null or empty cells as non‑candidates for duplicate marking
                    if (cell == null || cell.Type == CellValueType.IsNull)
                        continue;

                    string cellValue = cell.StringValue?.Trim() ?? string.Empty;
                    if (string.IsNullOrEmpty(cellValue))
                        continue;

                    if (!valueRowsMap.TryGetValue(cellValue, out List<int> rows))
                    {
                        rows = new List<int>();
                        valueRowsMap[cellValue] = rows;
                    }
                    rows.Add(row);
                }

                // Prepare a style with red background
                Style redStyle = workbook.CreateStyle();
                redStyle.ForegroundColor = Color.Red;
                redStyle.Pattern = BackgroundType.Solid;

                // Second pass: apply style to duplicates
                int duplicateCount = 0;
                foreach (KeyValuePair<string, List<int>> kvp in valueRowsMap)
                {
                    List<int> rows = kvp.Value;
                    if (rows.Count > 1) // Duplicate found
                    {
                        foreach (int dupRow in rows)
                        {
                            Cell dupCell = cells[dupRow, targetColumnIndex];
                            dupCell.SetStyle(redStyle);
                            duplicateCount++;
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Processing complete. {duplicateCount} duplicate cell(s) highlighted in red.");
                Console.WriteLine($"Modified workbook saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
