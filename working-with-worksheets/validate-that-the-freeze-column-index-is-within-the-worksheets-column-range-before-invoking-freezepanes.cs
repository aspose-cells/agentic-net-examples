using System;
using System.IO;
using Aspose.Cells;

namespace FreezePanesValidationDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output workbooks
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook;

            // Load existing workbook or create a new one
            if (File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }
            }
            else
            {
                workbook = new Workbook();
                Console.WriteLine("Created a new workbook because input file was not found.");
            }

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Example freeze position (zero‑based indexes)
            int freezeRow = 2;      // Freeze at row index 2 (third row)
            int freezeColumn = 4;   // Freeze at column index 4 (fifth column)

            // Determine the current used range limits
            int maxRowIndex = worksheet.Cells.MaxDataRow;       // zero‑based
            int maxColumnIndex = worksheet.Cells.MaxDataColumn; // zero‑based

            // Validate row index
            if (freezeRow < 0 || freezeRow > maxRowIndex)
            {
                Console.WriteLine($"Row index {freezeRow} is out of range. Valid range: 0 – {maxRowIndex}");
                return;
            }

            // Validate column index
            if (freezeColumn < 0 || freezeColumn > maxColumnIndex)
            {
                Console.WriteLine($"Column index {freezeColumn} is out of range. Valid range: 0 – {maxColumnIndex}");
                return;
            }

            // Number of rows/columns to freeze (everything above/left of the freeze position)
            int frozenRows = freezeRow;
            int frozenColumns = freezeColumn;

            // Ensure at least one pane will be frozen
            if (frozenRows == 0 && frozenColumns == 0)
            {
                Console.WriteLine("Both frozenRows and frozenColumns are zero – nothing will be frozen.");
                return;
            }

            try
            {
                // Apply FreezePanes with validated parameters
                worksheet.FreezePanes(freezeRow, freezeColumn, frozenRows, frozenColumns);
                Console.WriteLine($"FreezePanes applied at row {freezeRow}, column {freezeColumn} " +
                                  $"with {frozenRows} frozen rows and {frozenColumns} frozen columns.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while freezing panes: {ex.Message}");
                return;
            }

            // Save the workbook
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}