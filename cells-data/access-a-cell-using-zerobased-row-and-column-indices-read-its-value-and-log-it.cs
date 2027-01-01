using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Load an existing workbook (replace with your actual file path)
        Workbook workbook = new Workbook("input.xlsx");

        // Access the first worksheet (zero‑based index)
        Worksheet sheet = workbook.Worksheets[0];

        // Define zero‑based row and column indices
        int rowIndex = 0;    // First row
        int columnIndex = 0; // First column (A)

        // Access the cell using zero‑based indices
        Cell cell = sheet.Cells[rowIndex, columnIndex];

        // Read the cell value (as object)
        object cellValue = cell.Value;

        // Log the value to the console
        Console.WriteLine($"Value at row {rowIndex}, column {columnIndex}: {cellValue}");
    }
}