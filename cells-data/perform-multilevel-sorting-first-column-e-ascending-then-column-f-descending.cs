using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Aspose.Cells;

class MultiLevelSortExample
{
    static void Main()
    {
        const string inputPath = "Input.xlsx";
        const string outputPath = "Output.xlsx";

        // Verify that the input file exists to avoid FileNotFoundException
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file not found: {inputPath}");
            return;
        }

        try
        {
            // Load the existing workbook
            Workbook workbook = new Workbook(inputPath);
            Worksheet worksheet = workbook.Worksheets[0];

            // Determine the last row that contains data
            int lastDataRow = worksheet.Cells.MaxDataRow;

            // If there is no data beyond the header, nothing to sort
            if (lastDataRow < 1)
            {
                Console.WriteLine("No data rows found to sort.");
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to {outputPath}");
                return;
            }

            // Collect rows (excluding header row at index 0) into a list
            var rows = new List<object[]>();
            for (int r = 1; r <= lastDataRow; r++)
            {
                // Columns E (4) and F (5) are the sort keys; capture all columns up to MaxDataColumn
                int maxCol = worksheet.Cells.MaxDataColumn;
                var rowValues = new object[maxCol + 1];
                for (int c = 0; c <= maxCol; c++)
                {
                    rowValues[c] = worksheet.Cells[r, c].Value;
                }
                rows.Add(rowValues);
            }

            // Perform multi‑level sort: first by column E (index 4) ascending, then by column F (index 5) descending
            var sortedRows = rows
                .OrderBy(row => row.Length > 4 ? row[4] : null, Comparer<object>.Default)
                .ThenByDescending(row => row.Length > 5 ? row[5] : null, Comparer<object>.Default)
                .ToList();

            // Write sorted data back to the worksheet starting at row 1
            for (int i = 0; i < sortedRows.Count; i++)
            {
                var rowValues = sortedRows[i];
                for (int c = 0; c < rowValues.Length; c++)
                {
                    worksheet.Cells[i + 1, c].PutValue(rowValues[c]);
                }
            }

            // Save the workbook with the sorted data
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to {outputPath}");
        }
        catch (Exception ex)
        {
            // Handle any runtime exceptions gracefully
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}