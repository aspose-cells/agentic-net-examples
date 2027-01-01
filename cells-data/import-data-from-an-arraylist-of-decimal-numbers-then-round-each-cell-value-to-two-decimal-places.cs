using System;
using System.Collections;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Prepare the source data as an ArrayList of decimal numbers
        ArrayList data = new ArrayList
        {
            12.3456m,
            78.9012m,
            34.5678m,
            90.1234m
        };

        // Create a new workbook (lifecycle rule: create)
        Workbook workbook = new Workbook();

        // Get the first worksheet
        Worksheet sheet = workbook.Worksheets[0];

        // Import the ArrayList into the worksheet starting at cell A1 (row 0, column 0)
        // The data will be placed horizontally across the first row
        sheet.Cells.ImportArrayList(data, 0, 0, false);

        // Round each imported cell value to two decimal places
        for (int col = 0; col < data.Count; col++)
        {
            Cell cell = sheet.Cells[0, col];
            if (cell.Value != null && cell.Value is decimal)
            {
                decimal original = (decimal)cell.Value;
                decimal rounded = Math.Round(original, 2);
                cell.PutValue(rounded);
            }
        }

        // Save the workbook to a file (lifecycle rule: save)
        workbook.Save("RoundedData.xlsx");
    }
}