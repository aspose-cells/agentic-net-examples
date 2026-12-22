using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {Path.GetFullPath(inputPath)}");
                return;
            }

            // Load the existing workbook
            Workbook workbook = new Workbook(inputPath);

            // Get the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Obtain the maximum display range of the worksheet
            Aspose.Cells.Range maxRange = sheet.Cells.MaxDisplayRange;

            // Determine the start and end indices of the range
            int startRow = maxRange.FirstRow;
            int endRow = maxRange.FirstRow + maxRange.RowCount - 1;
            int startCol = maxRange.FirstColumn;
            int endCol = maxRange.FirstColumn + maxRange.ColumnCount - 1;

            // Counter for non‑empty cells
            int nonEmptyCount = 0;

            // Iterate through each cell in the maximum display range
            for (int row = startRow; row <= endRow; row++)
            {
                for (int col = startCol; col <= endCol; col++)
                {
                    Cell cell = sheet.Cells[row, col];
                    // Check if the cell is not empty
                    if (cell.Value != null && !string.IsNullOrEmpty(cell.StringValue))
                    {
                        nonEmptyCount++;
                    }
                }
            }

            // Output the result
            Console.WriteLine($"Number of non‑empty cells in the maximum display range: {nonEmptyCount}");

            // Save the workbook if needed (optional)
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to: {Path.GetFullPath(outputPath)}");
        }
        catch (Exception ex)
        {
            // Handle unexpected errors gracefully
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}