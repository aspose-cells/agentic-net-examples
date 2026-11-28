// Title: C# Aspose.Cells example: Apply an AutoFilter to display only rows with Status = "Completed" and hide the rest
// Common Searches: C# Aspose.Cells filter rows where Status column equals Completed | How to hide rows that are not Completed using Aspose.Cells AutoFilter | Programmatically set an Excel AutoFilter for a specific column in .NET | Aspose.Cells custom filter on a column value in C# | Apply AutoFilter to an Excel sheet and hide non‑matching rows with Aspose.Cells
// Tags: Aspose.Cells AutoFilter custom filter C# | filter rows by column value Excel .NET | hide non‑matching rows Aspose.Cells | status column equal Completed Excel automation | apply autofilter programmatically C#

using System;
using Aspose.Cells;

// The sample loads an Excel workbook, identifies the "Status" header, defines an AutoFilter range covering the used cells, applies a custom filter that keeps only rows where the Status column equals "Completed", refreshes the filter to hide all other rows, and saves the updated workbook.
class Program
{
    static void Main()
    {
        // Paths – adjust as needed
        string inputFile = "input.xlsx";
        string outputFile = "output.xlsx";

        // Verify input file exists
        if (!System.IO.File.Exists(inputFile))
        {
            Console.WriteLine($"Input file not found: {inputFile}");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputFile);
            Worksheet sheet = workbook.Worksheets[0]; // work with the first worksheet

            // Determine the used range
            Cells cells = sheet.Cells;
            int maxRow = cells.MaxDataRow;      // zero‑based index of last row with data
            int maxCol = cells.MaxDataColumn;   // zero‑based index of last column with data

            // Find the column index of the header "Status" in the first row (row 0)
            int statusColIndex = -1;
            for (int col = 0; col <= maxCol; col++)
            {
                string header = cells[0, col].StringValue?.Trim();
                if (string.Equals(header, "Status", StringComparison.OrdinalIgnoreCase))
                {
                    statusColIndex = col;
                    break;
                }
            }

            if (statusColIndex == -1)
            {
                Console.WriteLine("Column \"Status\" not found in the first row.");
                return;
            }

            // Define the autofilter range (including header row)
            // Example: "A1:D10"
            string startCell = cells[0, 0].Name; // top‑left cell of the used range
            string endCell = cells[maxRow, maxCol].Name;
            sheet.AutoFilter.Range = $"{startCell}:{endCell}";

            // Apply filter: keep rows where Status = "Completed"
            // FilterOperatorType.Equal is used for exact match
            sheet.AutoFilter.Custom(statusColIndex, FilterOperatorType.Equal, "Completed");

            // Refresh the filter to hide non‑matching rows
            sheet.AutoFilter.Refresh();

            // Save the result
            workbook.Save(outputFile);
            Console.WriteLine($"Filter applied successfully. Result saved to {outputFile}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
