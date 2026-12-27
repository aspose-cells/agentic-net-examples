using System;
using System.Text.RegularExpressions;
using Aspose.Cells;

class WorkbookToCsvWithPhoneFormatter
{
    static void Main()
    {
        // Load the source workbook (replace with your actual file path)
        Workbook workbook = new Workbook("input.xlsx");

        // Define a regular expression to extract digits from a phone number
        Regex digitsOnly = new Regex(@"\d");

        // Iterate through each worksheet in the workbook
        foreach (Worksheet sheet in workbook.Worksheets)
        {
            Cells cells = sheet.Cells;

            // Determine the used range to avoid iterating over empty cells
            int maxRow = cells.MaxDataRow;
            int maxCol = cells.MaxDataColumn;

            for (int row = 0; row <= maxRow; row++)
            {
                for (int col = 0; col <= maxCol; col++)
                {
                    Cell cell = cells[row, col];
                    if (cell == null || cell.Value == null)
                        continue;

                    string originalText = cell.Value.ToString();

                    // Extract all digits from the cell value
                    string digits = string.Concat(digitsOnly.Matches(originalText));

                    // If we have exactly 10 digits, format as (###) ###-####
                    if (digits.Length == 10)
                    {
                        string formatted = $"({digits.Substring(0, 3)}) {digits.Substring(3, 3)}-{digits.Substring(6, 4)}";
                        cell.PutValue(formatted);
                    }
                }
            }
        }

        // Save the modified workbook as CSV (the first worksheet will be saved)
        workbook.Save("output.csv", SaveFormat.Csv);
    }
}