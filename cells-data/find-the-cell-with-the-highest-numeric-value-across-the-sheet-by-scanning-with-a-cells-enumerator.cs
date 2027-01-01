using Aspose.Cells;
using System;

class Program
{
    static void Main()
    {
        // Load the workbook (replace with your actual file path)
        Workbook workbook = new Workbook("input.xlsx");

        // Get the first worksheet
        Worksheet sheet = workbook.Worksheets[0];

        // Variables to keep track of the highest numeric value and its cell address
        double maxValue = double.MinValue;
        string maxCellAddress = string.Empty;

        // Enumerate all cells in the worksheet
        foreach (Cell cell in sheet.Cells)
        {
            // Consider only numeric cells
            if (cell.Type == CellValueType.IsNumeric)
            {
                double currentValue = cell.DoubleValue;
                if (currentValue > maxValue)
                {
                    maxValue = currentValue;
                    maxCellAddress = cell.Name; // e.g., "B5"
                }
            }
        }

        // Output the result
        Console.WriteLine($"Highest numeric value: {maxValue} found at cell {maxCellAddress}");

        // Optionally write the result back to the sheet (e.g., cell A1)
        sheet.Cells["A1"].PutValue($"Max: {maxValue} at {maxCellAddress}");

        // Save the workbook (replace with your desired output path)
        workbook.Save("output.xlsx");
    }
}