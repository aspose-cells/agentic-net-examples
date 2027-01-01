using System;
using Aspose.Cells;

namespace AsposeCellsFreezePanesDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Validate input file existence
            if (!System.IO.File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                // Work with the first worksheet (you can change the index as needed)
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Determine the header row index.
                //    For this example we assume the header is the first non‑empty row.
                // ------------------------------------------------------------
                int headerRowIndex = FindFirstNonEmptyRow(sheet);
                if (headerRowIndex < 0)
                {
                    Console.WriteLine("Error: Could not locate a header row (no data found).");
                    return;
                }
                Console.WriteLine($"Header row found at index {headerRowIndex} (Excel row {headerRowIndex + 1}).");

                // ------------------------------------------------------------
                // 2. Insert new rows before the header.
                // ------------------------------------------------------------
                int rowsToInsert = 2; // number of rows you want to add before the header
                sheet.Cells.InsertRows(headerRowIndex, rowsToInsert);
                Console.WriteLine($"{rowsToInsert} rows inserted before the header.");

                // ------------------------------------------------------------
                // 3. Re‑calculate the freeze row index.
                //    If the worksheet already had frozen panes we need to shift them.
                //    For simplicity we assume the original freeze was set to freeze the header row.
                // ------------------------------------------------------------
                // Original freeze settings (before insertion). Adjust if you have different logic.
                int originalFreezeRows = headerRowIndex; // number of rows frozen originally (header row)
                int originalFreezeColumns = 0;           // assuming no column freeze

                // New freeze rows after insertion
                int newFreezeRows = originalFreezeRows + rowsToInsert;

                // Apply FreezePanes again with the new indices.
                // The first two parameters specify the cell where the split occurs.
                // The last two parameters specify how many rows/columns are frozen.
                sheet.FreezePanes(newFreezeRows, originalFreezeColumns, newFreezeRows, originalFreezeColumns);
                Console.WriteLine($"Freeze panes reapplied: {newFreezeRows} rows frozen.");

                // ------------------------------------------------------------
                // 4. Save the modified workbook.
                // ------------------------------------------------------------
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Finds the first row that contains at least one non‑empty cell.
        /// Returns -1 if the worksheet is completely empty.
        /// </summary>
        private static int FindFirstNonEmptyRow(Worksheet sheet)
        {
            Cells cells = sheet.Cells;
            int maxRow = cells.MaxDataRow; // zero‑based index of the last row with data
            for (int row = 0; row <= maxRow; row++)
            {
                int maxCol = cells.MaxDataColumn;
                for (int col = 0; col <= maxCol; col++)
                {
                    if (cells[row, col].Type != CellValueType.IsNull)
                    {
                        return row;
                    }
                }
            }
            return -1;
        }
    }
}