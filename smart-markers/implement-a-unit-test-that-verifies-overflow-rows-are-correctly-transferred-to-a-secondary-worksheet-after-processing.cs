// Title: C# unit test with Aspose.Cells to verify overflow rows are moved to a secondary worksheet
// Common Searches: Aspose.Cells unit test for moving rows that exceed max rows per worksheet | C# verify overflow rows are transferred to a new worksheet with Aspose.Cells | how to split large worksheet into overflow sheet using Aspose.Cells in a test | testing row overflow handling in Aspose.Cells workbook C# | assert secondary worksheet creation after exceeding row limit Aspose.Cells
// Tags: overflow row handling Aspose.Cells | worksheet row limit splitting Aspose.Cells | secondary worksheet creation Aspose.Cells | data integrity verification after row overflow Aspose.Cells | unit testing Aspose.Cells workbook manipulation

using System;
using Aspose.Cells;

namespace AsposeCellsOverflowTest
{
    // The example creates a workbook with 2000 rows in column A, runs OverflowProcessor.TransferOverflowRows with a 1000‑row limit, and asserts that a second worksheet named "Overflow_1" is added, the primary sheet contains exactly 1000 rows, the overflow sheet holds the remaining rows, and all original integer values are preserved in both sheets.
    public class OverflowProcessor
    {
        /// <param name="workbook">The workbook to process.</param>
        /// <param name="maxRowsPerSheet">Maximum number of data rows allowed in a single worksheet.</param>
        public static void TransferOverflowRows(Workbook workbook, int maxRowsPerSheet)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            if (maxRowsPerSheet <= 0) throw new ArgumentOutOfRangeException(nameof(maxRowsPerSheet));

            try
            {
                // Iterate over a snapshot of worksheet indexes because we may add new sheets during the loop.
                int sheetIndex = 0;
                while (sheetIndex < workbook.Worksheets.Count)
                {
                    Worksheet sourceSheet = workbook.Worksheets[sheetIndex];
                    // MaxDataRow is zero‑based; add 1 to get the count of rows that actually contain data.
                    int totalDataRows = sourceSheet.Cells.MaxDataRow + 1;

                    if (totalDataRows > maxRowsPerSheet)
                    {
                        // Create a new worksheet to hold overflow rows.
                        string overflowSheetName = $"Overflow_{sheetIndex + 1}";
                        Worksheet overflowSheet = workbook.Worksheets.Add(overflowSheetName);

                        int overflowStart = maxRowsPerSheet;                     // zero‑based index where overflow begins
                        int overflowCount = totalDataRows - maxRowsPerSheet;    // number of rows to move

                        // Determine the overall last column with data in the source sheet.
                        int maxCol = sourceSheet.Cells.MaxDataColumn;

                        // Copy each overflow row cell‑by‑cell to the new sheet.
                        for (int r = 0; r < overflowCount; r++)
                        {
                            int sourceRow = overflowStart + r;
                            int destRow = r;

                            for (int c = 0; c <= maxCol; c++)
                            {
                                Cell srcCell = sourceSheet.Cells[sourceRow, c];
                                if (srcCell != null && srcCell.Type != CellValueType.IsNull)
                                {
                                    Cell destCell = overflowSheet.Cells[destRow, c];
                                    destCell.PutValue(srcCell.Value);
                                    // Preserve style if needed.
                                    destCell.SetStyle(srcCell.GetStyle());
                                }
                            }
                        }

                        // Delete the overflow rows from the original sheet.
                        sourceSheet.Cells.DeleteRows(overflowStart, overflowCount);
                    }

                    sheetIndex++;
                }
            }
            catch (Exception ex)
            {
                // Wrap any unexpected exception with context information.
                throw new Exception("Error during overflow processing: " + ex.Message, ex);
            }
        }
    }

    public class OverflowProcessorTests
    {
        private const int MaxRowsPerSheet = 1000;
        private const int TotalRowsToCreate = 2000; // 2 × MaxRowsPerSheet

        // Simple assertion helper that throws an exception on failure.
        private static void Assert(bool condition, string message)
        {
            if (!condition)
                throw new Exception("ASSERTION FAILED: " + message);
        }

        public void OverflowRowsAreTransferredToSecondaryWorksheet()
        {
            try
            {
                // Arrange: create workbook and populate data.
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                ws.Name = "Primary";

                for (int i = 0; i < TotalRowsToCreate; i++)
                {
                    // Fill column A with the row index for easy verification.
                    ws.Cells[i, 0].PutValue(i);
                }

                // Act: process overflow.
                OverflowProcessor.TransferOverflowRows(wb, MaxRowsPerSheet);

                // Assert: workbook should now contain two worksheets.
                Assert(wb.Worksheets.Count == 2,
                    $"Expected exactly two worksheets after overflow processing, but found {wb.Worksheets.Count}.");

                Worksheet primary = wb.Worksheets["Primary"];
                Worksheet overflow = wb.Worksheets["Overflow_1"];

                // Verify row counts.
                int primaryRows = primary.Cells.MaxDataRow + 1;
                int overflowRows = overflow.Cells.MaxDataRow + 1;

                Assert(primaryRows == MaxRowsPerSheet,
                    $"Primary sheet should contain exactly {MaxRowsPerSheet} rows, but contains {primaryRows}.");

                Assert(overflowRows == TotalRowsToCreate - MaxRowsPerSheet,
                    $"Overflow sheet should contain the remaining rows ({TotalRowsToCreate - MaxRowsPerSheet}), but contains {overflowRows}.");

                // Verify that data integrity is preserved in the primary sheet.
                for (int i = 0; i < MaxRowsPerSheet; i++)
                {
                    Assert(primary.Cells[i, 0].IntValue == i,
                        $"Primary sheet row {i} should retain original value {i}, but found {primary.Cells[i, 0].IntValue}.");
                }

                // Verify that data integrity is preserved in the overflow sheet.
                for (int i = 0; i < overflowRows; i++)
                {
                    int expectedValue = MaxRowsPerSheet + i;
                    Assert(overflow.Cells[i, 0].IntValue == expectedValue,
                        $"Overflow sheet row {i} should contain original value {expectedValue}, but found {overflow.Cells[i, 0].IntValue}.");
                }
            }
            catch (Exception ex)
            {
                // Rethrow to be handled by the caller.
                throw new Exception("Test execution failed: " + ex.Message, ex);
            }
        }
    }

    public class Program
    {
        public static void Main(string[] args)
        {
            try
            {
                // Run the test manually without a test runner.
                var testInstance = new OverflowProcessorTests();
                testInstance.OverflowRowsAreTransferredToSecondaryWorksheet();

                Console.WriteLine("TEST PASSED: Overflow rows were correctly transferred to the secondary worksheet.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"TEST FAILED: {ex.GetType().Name} - {ex.Message}");
                Environment.Exit(1);
            }
        }
    }
}
