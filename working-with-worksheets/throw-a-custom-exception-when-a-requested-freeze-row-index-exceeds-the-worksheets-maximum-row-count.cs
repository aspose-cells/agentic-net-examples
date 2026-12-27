using System;
using Aspose.Cells;

namespace FreezeRowExample
{
    // Custom exception to be thrown when the requested freeze row index is out of range
    public class FreezeRowOutOfRangeException : Exception
    {
        public FreezeRowOutOfRangeException() : base() { }

        public FreezeRowOutOfRangeException(string message) : base(message) { }

        public FreezeRowOutOfRangeException(string message, Exception inner) : base(message, inner) { }
    }

    class Program
    {
        /// <summary>
        /// Attempts to freeze panes at the specified row index.
        /// Throws FreezeRowOutOfRangeException if the index exceeds the worksheet's maximum row count.
        /// </summary>
        /// <param name="worksheet">Target worksheet.</param>
        /// <param name="freezeRowIndex">Zero‑based row index to freeze (the first visible row in the bottom pane).</param>
        static void FreezeRow(Worksheet worksheet, int freezeRowIndex)
        {
            // Aspose.Cells uses zero‑based indexes for rows and columns.
            // Determine the maximum row index that the worksheet can contain.
            // Excel's maximum rows are 1,048,576 (zero‑based max index = 1,048,575).
            const int ExcelMaxRows = 1048576;
            int maxRowIndex = ExcelMaxRows - 1; // zero‑based

            // Additionally, we can consider the last used row in the sheet.
            // This is optional but demonstrates how to combine both limits.
            int lastUsedRowIndex = worksheet.Cells.MaxDataRow; // zero‑based

            // Use the stricter of the two limits (Excel's hard limit).
            if (freezeRowIndex > maxRowIndex)
            {
                throw new FreezeRowOutOfRangeException(
                    $"Requested freeze row index {freezeRowIndex} exceeds the worksheet's maximum row count of {ExcelMaxRows}.");
            }

            // If you also want to guard against freezing beyond the last used row, uncomment the following:
            // if (freezeRowIndex > lastUsedRowIndex + 1)
            // {
            //     throw new FreezeRowOutOfRangeException(
            //         $"Requested freeze row index {freezeRowIndex} exceeds the last used row ({lastUsedRowIndex + 1}).");
            // }

            // Perform the freeze operation.
            // FreezePanes(row, column, freezedRows, freezedColumns)
            // Here we freeze rows only, so column = 0.
            worksheet.FreezePanes(freezeRowIndex, 0, freezeRowIndex, 0);
        }

        static void Main(string[] args)
        {
            // Create a new workbook and obtain the first worksheet.
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Demo";

            // Populate some sample data to have a realistic sheet.
            for (int i = 0; i < 20; i++)
            {
                sheet.Cells[i, 0].PutValue($"Row {i + 1}");
                sheet.Cells[i, 1].PutValue(i * 10);
            }

            // Example 1: Valid freeze row (within limits)
            try
            {
                int validFreezeRow = 5; // Freeze after row 5 (zero‑based index)
                FreezeRow(sheet, validFreezeRow);
                Console.WriteLine($"Successfully froze panes after row {validFreezeRow}.");
            }
            catch (FreezeRowOutOfRangeException ex)
            {
                Console.WriteLine("Validation error (valid case): " + ex.Message);
            }
            catch (Exception ex)
            {
                Console.WriteLine("Unexpected error (valid case): " + ex.Message);
            }

            // Example 2: Invalid freeze row (exceeds Excel's maximum rows)
            try
            {
                int invalidFreezeRow = 2_000_000; // Deliberately beyond Excel's row limit
                FreezeRow(sheet, invalidFreezeRow);
                Console.WriteLine($"Successfully froze panes after row {invalidFreezeRow} (this should not happen).");
            }
            catch (FreezeRowOutOfRangeException ex)
            {
                Console.WriteLine("Caught custom exception as expected: " + ex.Message);
            }
            catch (Exception ex)
            {
                Console.WriteLine("Unexpected error (invalid case): " + ex.Message);
            }

            // Save the workbook to verify that the valid freeze persisted.
            string outputPath = "FreezeRowDemo.xlsx";
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}