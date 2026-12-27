using System;
using Aspose.Cells;

namespace FreezePanesDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DemoSheet";

                // -----------------------------------------------------------------
                // 2. Populate some sample data (optional, just for visual reference)
                // -----------------------------------------------------------------
                for (int row = 0; row < 20; row++)
                {
                    for (int col = 0; col < 5; col++)
                    {
                        sheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                    }
                }

                // -----------------------------------------------------------------
                // 3. Initial freeze: freeze first 3 rows and first 3 columns
                //    Freeze position is cell C3 (row index 3, column index 3, 1‑based in UI)
                // -----------------------------------------------------------------
                int initialRow = 3;      // zero‑based index for FreezePanes method
                int initialColumn = 3;
                int frozenRows = 3;
                int frozenColumns = 3;

                sheet.FreezePanes(initialRow, initialColumn, frozenRows, frozenColumns);
                Console.WriteLine($"Initial freeze applied at row {initialRow}, column {initialColumn}.");

                // -----------------------------------------------------------------
                // 4. Insert rows that affect the frozen area.
                //    Insert 2 rows *above* the original freeze row (at index 2, i.e., before row 3)
                // -----------------------------------------------------------------
                int insertAtRow = 2; // zero‑based index where new rows will be inserted
                int rowsToInsert = 2;
                sheet.Cells.InsertRows(insertAtRow, rowsToInsert);
                Console.WriteLine($"{rowsToInsert} rows inserted at index {insertAtRow}.");

                // -----------------------------------------------------------------
                // 5. Unfreeze the panes (remove any existing freeze)
                //    If UnfreezePanes is unavailable, use FreezePanes with zeros.
                // -----------------------------------------------------------------
                sheet.FreezePanes(0, 0, 0, 0);
                Console.WriteLine("Panes unfrozen.");

                // -----------------------------------------------------------------
                // 6. Re‑apply freeze with updated indices.
                //    Because we inserted rows before the original freeze row,
                //    the freeze row index must be increased by the number of inserted rows.
                // -----------------------------------------------------------------
                int updatedRow = initialRow + rowsToInsert; // 3 + 2 = 5
                sheet.FreezePanes(updatedRow, initialColumn, frozenRows, frozenColumns);
                Console.WriteLine($"Freeze reapplied at updated row {updatedRow}, column {initialColumn}.");

                // -----------------------------------------------------------------
                // 7. Save the workbook to verify the result
                // -----------------------------------------------------------------
                string outputPath = "FreezePanesAfterInsert.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}