using Aspose.Cells;
using System;

class Program
{
    static void Main()
    {
        // Load the workbook from a file
        Workbook workbook = new Workbook("input.xlsx");

        // Get the first worksheet (adjust index if needed)
        Worksheet worksheet = workbook.Worksheets[0];

        // Define the column to inspect (0‑based index, e.g., 0 = column A)
        int columnIndex = 0;

        // Define the keyword to count
        string keyword = "target";

        int occurrenceCount = 0;

        // Loop through all rows that contain data in the worksheet
        for (int row = 0; row <= worksheet.Cells.MaxDataRow; row++)
        {
            // Access the cell at the current row and specified column
            Cell cell = worksheet.Cells[row, columnIndex];

            // Retrieve the raw string value of the cell
            string cellValue = cell.StringValue;

            // If the cell contains the keyword, increment the counter
            if (!string.IsNullOrEmpty(cellValue) && cellValue.Contains(keyword))
            {
                occurrenceCount++;
            }
        }

        // Log the total number of occurrences
        Console.WriteLine($"Total occurrences of \"{keyword}\" in column {columnIndex + 1}: {occurrenceCount}");
    }
}