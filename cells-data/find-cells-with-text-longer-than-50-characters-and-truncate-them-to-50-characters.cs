using System;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Input and output file paths (adjust as needed)
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);
            Console.WriteLine($"Loaded workbook: {inputPath}");

            // Iterate through all worksheets
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                // Scan each used cell
                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];

                        // Process only string cells
                        if (cell.Type == CellValueType.IsString)
                        {
                            string text = cell.StringValue;
                            if (!string.IsNullOrEmpty(text) && text.Length > 50)
                            {
                                string truncated = text.Substring(0, 50);
                                cell.PutValue(truncated);
                                Console.WriteLine(
                                    $"Truncated cell {sheet.Name}!{CellReference(row, col)} " +
                                    $"from {text.Length} to 50 characters.");
                            }
                        }
                    }
                }
            }

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved as: {outputPath}");
        }
        catch (Exception ex)
        {
            // Report any errors without hiding them
            Console.Error.WriteLine($"Error: {ex.Message}");
            Console.Error.WriteLine(ex.StackTrace);
        }
    }

    // Helper to convert zero‑based row/column indexes to Excel A1 style reference
    private static string CellReference(int rowIndex, int columnIndex)
    {
        // Convert column number to letters (A, B, ..., Z, AA, AB, ...)
        string columnName = "";
        int dividend = columnIndex + 1;
        while (dividend > 0)
        {
            int modulo = (dividend - 1) % 26;
            columnName = Convert.ToChar('A' + modulo) + columnName;
            dividend = (dividend - modulo) / 26;
        }

        // Row numbers are 1‑based in Excel
        int rowNumber = rowIndex + 1;
        return $"{columnName}{rowNumber}";
    }
}