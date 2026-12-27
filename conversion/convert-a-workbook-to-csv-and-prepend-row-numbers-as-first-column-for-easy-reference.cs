using System;
using Aspose.Cells;

class WorkbookToCsvWithRowNumbers
{
    static void Main()
    {
        // Load the existing workbook (replace with your actual file path)
        Workbook workbook = new Workbook("input.xlsx");

        // Access the first worksheet (you can modify this to target a specific sheet)
        Worksheet sheet = workbook.Worksheets[0];

        // Insert a new column at the very beginning (index 0) to hold row numbers
        sheet.Cells.InsertColumn(0);

        // Determine the last row that contains data
        int lastRow = sheet.Cells.MaxDataRow;

        // Populate the new first column with sequential row numbers (starting from 1)
        for (int row = 0; row <= lastRow; row++)
        {
            // PutValue writes the integer value into the cell
            sheet.Cells[row, 0].PutValue(row + 1);
        }

        // Save the modified workbook as CSV (the first worksheet is exported by default)
        workbook.Save("output.csv", SaveFormat.Csv);
    }
}