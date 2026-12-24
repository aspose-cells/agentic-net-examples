using System;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace MoveRangePreserveFreezePanes
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Demo";

                // Populate some data in the source range (A5:B7)
                sheet.Cells["A5"].PutValue("Item1");
                sheet.Cells["B5"].PutValue(100);
                sheet.Cells["A6"].PutValue("Item2");
                sheet.Cells["B6"].PutValue(200);
                sheet.Cells["A7"].PutValue("Item3");
                sheet.Cells["B7"].PutValue(300);

                // Freeze panes at cell C3 with 2 frozen rows and 2 frozen columns
                // (row index 2, column index 2 because indexes are zero‑based)
                sheet.FreezePanes(2, 2, 2, 2);

                // Capture the current freeze pane settings
                int freezeRow, freezeColumn, frozenRows, frozenColumns;
                bool hasFreeze = sheet.GetFreezedPanes(out freezeRow, out freezeColumn, out frozenRows, out frozenColumns);
                Console.WriteLine($"Initial freeze panes - HasFreeze: {hasFreeze}, Row: {freezeRow}, Column: {freezeColumn}, FrozenRows: {frozenRows}, FrozenColumns: {frozenColumns}");

                // Define the source range (A5:B7) and the destination top‑left cell (D10)
                AsposeRange sourceRange = sheet.Cells.CreateRange("A5:B7");
                AsposeRange destRange = sheet.Cells.CreateRange("D10:E12");

                // Perform the move:
                // 1. Copy source to destination
                sourceRange.Copy(destRange);
                // 2. Clear the original cells (effectively a move)
                sourceRange.Clear();

                // Re‑apply the original freeze pane settings to guarantee they are unchanged
                if (hasFreeze)
                {
                    sheet.FreezePanes(freezeRow, freezeColumn, frozenRows, frozenColumns);
                }

                // Verify that freeze panes are still the same after the move
                int postRow, postColumn, postFrozenRows, postFrozenColumns;
                bool postHasFreeze = sheet.GetFreezedPanes(out postRow, out postColumn, out postFrozenRows, out postFrozenColumns);
                Console.WriteLine($"Post‑move freeze panes - HasFreeze: {postHasFreeze}, Row: {postRow}, Column: {postColumn}, FrozenRows: {postFrozenRows}, FrozenColumns: {postFrozenColumns}");

                bool freezeUnchanged = hasFreeze == postHasFreeze &&
                                       freezeRow == postRow &&
                                       freezeColumn == postColumn &&
                                       frozenRows == postFrozenRows &&
                                       frozenColumns == postFrozenColumns;

                Console.WriteLine($"Freeze panes unchanged after move: {freezeUnchanged}");

                // Save the workbook to verify the result manually if needed
                string outputPath = "MoveRangePreserveFreezePanes.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}