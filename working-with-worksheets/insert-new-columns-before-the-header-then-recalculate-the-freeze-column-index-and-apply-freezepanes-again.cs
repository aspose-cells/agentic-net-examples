using System;
using Aspose.Cells;

namespace FreezePanesAfterColumnInsert
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source workbook (ensure the file exists)
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Number of columns to insert before the header (e.g., 2 new columns)
            const int columnsToInsert = 2;

            // Row index of the header (0‑based). Assuming the first row contains headers.
            const int headerRowIndex = 0;

            // Validate input file existence
            if (!System.IO.File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet sheet = workbook.Worksheets[0]; // Work with the first worksheet

                // ------------------------------------------------------------
                // 1. Insert new columns before the header row
                // ------------------------------------------------------------
                // Insert at column index 0 (before column A)
                sheet.Cells.InsertColumns(0, columnsToInsert);
                Console.WriteLine($"{columnsToInsert} column(s) inserted at the beginning of the sheet.");

                // ------------------------------------------------------------
                // 2. Determine new freeze pane positions
                // ------------------------------------------------------------
                // Original freeze settings (if any) are unknown; for demonstration we
                // freeze the header row and the newly inserted columns.
                // After insertion, the header row is still at headerRowIndex (0),
                // but the columns we want to freeze are the newly added ones.
                // FreezePanes parameters:
                //   row          – index of the cell where the freeze starts (row index)
                //   column       – index of the cell where the freeze starts (column index)
                //   freezedRows  – number of rows to keep visible (top pane)
                //   freezedColumns – number of columns to keep visible (left pane)
                //
                // To freeze the header row and the inserted columns:
                //   freezedRows = headerRowIndex + 1 (because we want the header row visible)
                //   freezedColumns = columnsToInsert (the newly added columns)
                //   The freeze position cell is just below the frozen rows and to the right
                //   of the frozen columns, i.e., row = freezedRows, column = freezedColumns.
                int freezedRows = headerRowIndex + 1;          // 1 (header row)
                int freezedColumns = columnsToInsert;          // e.g., 2
                int freezeStartRow = freezedRows;              // row where pane starts (0‑based)
                int freezeStartColumn = freezedColumns;        // column where pane starts (0‑based)

                // Apply FreezePanes
                sheet.FreezePanes(freezeStartRow, freezeStartColumn, freezedRows, freezedColumns);
                Console.WriteLine($"Freeze panes applied: {freezedRows} row(s), {freezedColumns} column(s).");

                // ------------------------------------------------------------
                // 3. Save the modified workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}