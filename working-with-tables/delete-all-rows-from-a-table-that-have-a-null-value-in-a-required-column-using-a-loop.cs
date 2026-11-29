// Title: How to delete rows with null or blank values in a required column using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# delete rows where column A is empty | remove Excel rows with null values in a specific column using Aspose.Cells | loop through worksheet rows from bottom up and delete blank cells Aspose.Cells C# | C# code to delete rows with blank required column in an .xlsx file using Aspose.Cells | Aspose.Cells delete rows based on null cell value example
// Tags: delete rows based on null column Aspose.Cells | bottom‑up row deletion loop C# | Cells.DeleteRows method Aspose.Cells | check blank cell Aspose.Cells | save workbook after row removal Aspose.Cells

using System;
using Aspose.Cells;

namespace DeleteRowsWithNullColumn
{
    // The example loads an Excel workbook with Aspose.Cells, iterates rows from the last used row upward, checks the cell in a specified required column for null, blank, or whitespace, deletes any matching rows using Cells.DeleteRows, and saves the modified workbook to a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input Excel file
            const string inputPath = "input.xlsx";
            // Path to the output Excel file
            const string outputPath = "output.xlsx";

            // Index of the required column (0‑based). Change as needed.
            const int requiredColumnIndex = 0; // e.g., column A

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                // Get the first worksheet (adjust if needed)
                Worksheet worksheet = workbook.Worksheets[0];
                // Access the cells collection
                Cells cells = worksheet.Cells;

                // Determine the last used row in the worksheet
                int maxRow = cells.MaxDataRow; // zero‑based index of the last row that contains data

                // Loop from the bottom up to avoid index shifting when rows are deleted
                for (int rowIndex = maxRow; rowIndex >= 0; rowIndex--)
                {
                    // Get the cell in the required column for the current row
                    Cell cell = cells[rowIndex, requiredColumnIndex];

                    // Determine if the cell is "null" (blank, empty string, or contains only whitespace)
                    bool isNullOrBlank = cell == null ||
                                         cell.Type == CellValueType.IsNull ||
                                         string.IsNullOrWhiteSpace(cell.StringValue);

                    if (isNullOrBlank)
                    {
                        // Delete the entire row
                        // Cells.DeleteRows(rowIndex, totalRows) deletes 'totalRows' rows starting at 'rowIndex'
                        cells.DeleteRows(rowIndex, 1);
                        Console.WriteLine($"Deleted row {rowIndex + 1} (1‑based index) because column {requiredColumnIndex + 1} is null/blank.");
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Processing complete. Modified file saved as '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
