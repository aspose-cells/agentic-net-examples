using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Expect two arguments: the path to the Excel file and the keyword to search for.
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <input.xlsx> <keyword>");
            return;
        }

        string inputFile = args[0];
        string keyword = args[1];

        if (!File.Exists(inputFile))
        {
            Console.WriteLine($"Error: The file \"{inputFile}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the specified file.
            Workbook workbook = new Workbook(inputFile);

            int matchCount = 0;

            // Iterate through each worksheet in the workbook.
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;

                // Determine the used range to avoid scanning empty rows/columns.
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];

                        // Skip null or empty cells.
                        if (cell == null || cell.Type == CellValueType.IsNull)
                            continue;

                        // Retrieve the cell's displayed text.
                        string cellText = cell.StringValue;

                        if (!string.IsNullOrEmpty(cellText) &&
                            cellText.IndexOf(keyword, StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            matchCount++;
                        }
                    }
                }
            }

            Console.WriteLine($"Keyword \"{keyword}\" found in {matchCount} cell(s) across the workbook.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
        }
    }
}