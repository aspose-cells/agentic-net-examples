using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Path to the input Excel file. Adjust as necessary.
        string inputPath = "input.xlsx";

        // Verify that the file exists before attempting to load it.
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"File not found: \"{inputPath}\"");
            return;
        }

        Workbook workbook;
        try
        {
            // Load the workbook.
            workbook = new Workbook(inputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
            return;
        }

        // Use the first worksheet (index 0). Change if needed.
        Worksheet worksheet = workbook.Worksheets[0];

        try
        {
            // Enumerate rows using the Rows collection.
            foreach (Row row in worksheet.Cells.Rows)
            {
                int nonEmptyCount = 0;

                // Each Row implements IEnumerable<Cell>, allowing enumeration of its cells.
                foreach (Cell cell in row)
                {
                    // Count cells that are not null and not of type IsNull.
                    if (cell != null && cell.Type != CellValueType.IsNull)
                    {
                        nonEmptyCount++;
                    }
                }

                // Output the count for the current row.
                Console.WriteLine($"Row {row.Index}: {nonEmptyCount} non‑empty cell(s)");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error while processing rows: {ex.Message}");
        }
    }
}