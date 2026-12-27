using System;
using Aspose.Cells;

namespace FreezePaneAdjuster
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a sample workbook with data and an initial freeze point
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DataSheet";

                // Populate 20 rows of sample data
                for (int row = 0; row < 20; row++)
                {
                    sheet.Cells[row, 0].PutValue($"Item {row + 1}");
                    sheet.Cells[row, 1].PutValue(row * 10);
                }

                // Define the original freeze point (freeze first 10 rows, first column)
                int originalFreezeRow = 10;      // 1‑based index for FreezePanes method
                int originalFreezeColumn = 1;   // Freeze first column as well
                int frozenRows = originalFreezeRow;   // number of rows to keep visible
                int frozenColumns = originalFreezeColumn; // number of columns to keep visible

                // Apply the original freeze
                sheet.FreezePanes(originalFreezeRow, originalFreezeColumn, frozenRows, frozenColumns);
                Console.WriteLine($"Applied original freeze at row {originalFreezeRow}, column {originalFreezeColumn}.");

                // Save the workbook before modification (optional)
                workbook.Save("BeforeDeletion.xlsx", SaveFormat.Xlsx);
                Console.WriteLine("Saved workbook as 'BeforeDeletion.xlsx'.");

                // ---------------------------------------------------------------
                // 2. Delete rows above the intended freeze point
                // ---------------------------------------------------------------
                // Suppose we want to delete the first 3 rows (rows 0,1,2 in zero‑based indexing)
                int rowsToDelete = 3;
                sheet.Cells.DeleteRows(0, rowsToDelete);
                Console.WriteLine($"Deleted {rowsToDelete} rows from the top of the worksheet.");

                // ---------------------------------------------------------------
                // 3. Adjust FreezePanes parameters to reflect the new layout
                // ---------------------------------------------------------------
                // After deletion, the original freeze row shifts upward by the number of rows removed
                int newFreezeRow = originalFreezeRow - rowsToDelete; // still 1‑based for FreezePanes
                if (newFreezeRow <= 0)
                {
                    // If the new freeze row is zero or negative, unfreeze all panes
                    sheet.UnFreezePanes();
                    Console.WriteLine("New freeze row is <= 0; all panes have been unfrozen.");
                }
                else
                {
                    // Re‑apply freeze with the updated row index
                    sheet.FreezePanes(newFreezeRow, originalFreezeColumn, newFreezeRow, frozenColumns);
                    Console.WriteLine($"Adjusted freeze to new row {newFreezeRow}, column {originalFreezeColumn}.");
                }

                // Save the modified workbook
                workbook.Save("AfterDeletionAndAdjustedFreeze.xlsx", SaveFormat.Xlsx);
                Console.WriteLine("Saved modified workbook as 'AfterDeletionAndAdjustedFreeze.xlsx'.");
            }
            catch (Exception ex)
            {
                // Do not hide failures – output the full exception details
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}