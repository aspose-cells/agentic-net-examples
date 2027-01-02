using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using Aspose.Cells;

namespace DuplicateMarker
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            try
            {
                // Verify input file exists
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                // Work with the first worksheet (change index if needed)
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Column Q is the 17th column (zero‑based index 16)
                const int targetColumnIndex = 16;

                // Determine the last row that contains data in the worksheet
                int maxRow = cells.MaxDataRow;

                // Dictionary to keep track of values and the cells that contain them
                var valueMap = new Dictionary<string, List<Cell>>(StringComparer.OrdinalIgnoreCase);

                // First pass: collect cells per value
                for (int row = 0; row <= maxRow; row++)
                {
                    Cell cell = cells[row, targetColumnIndex];
                    // Skip null cells
                    if (cell == null)
                        continue;

                    // Skip cells with no value
                    if (cell.Value == null)
                        continue;

                    // Use the string representation of the cell's value
                    string cellValue = cell.StringValue?.Trim() ?? string.Empty;
                    if (cellValue.Length == 0)
                        continue;

                    if (!valueMap.TryGetValue(cellValue, out List<Cell> list))
                    {
                        list = new List<Cell>();
                        valueMap[cellValue] = list;
                    }
                    list.Add(cell);
                }

                // Prepare a red background style (will be reused)
                Style redStyle = workbook.CreateStyle();
                redStyle.ForegroundColor = Color.Red;
                redStyle.Pattern = BackgroundType.Solid;

                // Second pass: apply style to duplicate cells
                int duplicateCount = 0;
                foreach (var kvp in valueMap)
                {
                    List<Cell> duplicateCells = kvp.Value;
                    if (duplicateCells.Count > 1)
                    {
                        foreach (Cell dupCell in duplicateCells)
                        {
                            dupCell.SetStyle(redStyle);
                            duplicateCount++;
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Processing completed. {duplicateCount} duplicate cell(s) in column Q were highlighted.");
                Console.WriteLine($"Output saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}