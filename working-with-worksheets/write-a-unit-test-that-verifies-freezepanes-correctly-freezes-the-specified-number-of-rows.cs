using System;
using Aspose.Cells;

namespace FreezePanesUnitTest
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                FreezePanesTests.TestFreezeRows();
                Console.WriteLine("All FreezePanes tests passed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Test failed: {ex.Message}");
                Environment.Exit(1);
            }
        }
    }

    public static class FreezePanesTests
    {
        /// <summary>
        /// Verifies that FreezePanes correctly freezes the specified number of rows.
        /// </summary>
        public static void TestFreezeRows()
        {
            try
            {
                // Arrange: create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Define freeze parameters
                // To freeze the first 4 rows and no columns:
                // - The split occurs at row index 4 (zero‑based, i.e., the 5th row)
                // - Column index is 0 because no column split is required
                int freezeRowIndex = 4;          // zero‑based row index where the split occurs
                int freezeColumnIndex = 0;       // zero‑based column index (no column split)
                int expectedFrozenRows = 4;      // number of rows that should be frozen
                int expectedFrozenColumns = 0;   // number of columns that should be frozen

                // Act: apply FreezePanes
                worksheet.FreezePanes(freezeRowIndex, freezeColumnIndex, expectedFrozenRows, expectedFrozenColumns);

                // Retrieve the freeze information
                bool hasFreeze = worksheet.GetFreezedPanes(
                    out int actualRow,
                    out int actualColumn,
                    out int actualFrozenRows,
                    out int actualFrozenColumns);

                // Assert: the worksheet must report a frozen pane
                if (!hasFreeze)
                    throw new InvalidOperationException("Worksheet reports no frozen panes after FreezePanes call.");

                // Verify that the returned values match the expectations
                if (actualRow != freezeRowIndex)
                    throw new InvalidOperationException($"Expected freeze row index {freezeRowIndex}, but got {actualRow}.");

                if (actualColumn != freezeColumnIndex)
                    throw new InvalidOperationException($"Expected freeze column index {freezeColumnIndex}, but got {actualColumn}.");

                if (actualFrozenRows != expectedFrozenRows)
                    throw new InvalidOperationException($"Expected frozen rows {expectedFrozenRows}, but got {actualFrozenRows}.");

                if (actualFrozenColumns != expectedFrozenColumns)
                    throw new InvalidOperationException($"Expected frozen columns {expectedFrozenColumns}, but got {actualFrozenColumns}.");

                // Optional: save the workbook for manual inspection
                workbook.Save("FreezePanesTest.xlsx", SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                // Wrap any exception to provide context for the caller
                throw new Exception($"TestFreezeRows encountered an error: {ex.Message}", ex);
            }
        }
    }
}