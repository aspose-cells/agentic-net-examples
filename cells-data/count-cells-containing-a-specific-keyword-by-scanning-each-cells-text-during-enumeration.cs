// Title: Count case‑insensitive keyword occurrences in all cells of an Excel workbook using Aspose.Cells for .NET
// Common Searches: how to count case‑insensitive keyword occurrences in an Excel file with Aspose.Cells C# | C# Aspose.Cells enumerate used cells and search for a string across all worksheets | search for a specific word in every cell of a .xlsx and get total count using Aspose.Cells | Aspose.Cells count cells that contain a given keyword in a workbook | C# program to find and tally cells containing a particular text in Excel with Aspose.Cells
// Tags: keyword occurrence count Aspose.Cells | enumerate used cells .xlsx C# | cell StringValue API Aspose.Cells | search text across worksheets Aspose.Cells | case‑insensitive text match Excel C#

using System;
using System.IO;
using Aspose.Cells;

// The example loads an Excel workbook with Aspose.Cells, iterates through each worksheet's used range using MaxDataRow and MaxDataColumn, reads each cell's displayed text via the StringValue property, performs a case‑insensitive search for a supplied keyword, increments a counter for each matching cell, and prints the total number of cells containing the keyword, while handling missing files and runtime exceptions.
class Program
{
    static void Main(string[] args)
    {
        // Expect two arguments: path to the Excel file and the keyword to search for.
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <excelFilePath> <keyword>");
            return;
        }

        string excelFilePath = args[0];
        string keyword = args[1];

        if (!File.Exists(excelFilePath))
        {
            Console.WriteLine($"Error: The file \"{excelFilePath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the specified file.
            Workbook workbook = new Workbook(excelFilePath);

            int matchingCellCount = 0;

            // Iterate through each worksheet in the workbook.
            foreach (Worksheet worksheet in workbook.Worksheets)
            {
                // Use MaxDataRow/MaxDataColumn to limit enumeration to used cells.
                int maxRow = worksheet.Cells.MaxDataRow;
                int maxCol = worksheet.Cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = worksheet.Cells[row, col];

                        // Retrieve the cell's displayed text. This works for values, formulas, and rich text.
                        string cellText = cell.StringValue;

                        if (!string.IsNullOrEmpty(cellText) &&
                            cellText.IndexOf(keyword, StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            matchingCellCount++;
                        }
                    }
                }
            }

            Console.WriteLine($"Keyword \"{keyword}\" was found in {matchingCellCount} cell(s) across the workbook \"{Path.GetFileName(excelFilePath)}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
        }
    }
}
