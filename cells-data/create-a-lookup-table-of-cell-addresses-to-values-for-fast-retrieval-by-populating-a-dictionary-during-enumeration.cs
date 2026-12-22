using System;
using System.Collections.Generic;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Load an existing workbook (replace with your file path)
        Workbook workbook = new Workbook("input.xlsx");

        // Dictionary to store cell address (including sheet name) -> cell value
        Dictionary<string, object> lookupTable = new Dictionary<string, object>();

        // Enumerate each worksheet in the workbook
        foreach (Worksheet sheet in workbook.Worksheets)
        {
            // Get the used range of the worksheet
            Cells cells = sheet.Cells;
            int maxRow = cells.MaxDataRow;
            int maxColumn = cells.MaxDataColumn;

            // Loop through all used rows and columns
            for (int row = 0; row <= maxRow; row++)
            {
                for (int col = 0; col <= maxColumn; col++)
                {
                    Cell cell = cells[row, col];
                    if (cell != null && cell.Value != null)
                    {
                        // Build a unique key using sheet name and A1-style address
                        string address = cell.Name; // e.g., "A1"
                        string key = $"{sheet.Name}!{address}";
                        lookupTable[key] = cell.Value;
                    }
                }
            }
        }

        // Example of fast retrieval from the dictionary
        string lookupKey = "Sheet1!B2";
        if (lookupTable.TryGetValue(lookupKey, out object retrievedValue))
        {
            Console.WriteLine($"Value at {lookupKey} = {retrievedValue}");
        }
        else
        {
            Console.WriteLine($"No value found for {lookupKey}");
        }

        // Save the workbook if any modifications were made
        workbook.Save("output.xlsx");
    }
}