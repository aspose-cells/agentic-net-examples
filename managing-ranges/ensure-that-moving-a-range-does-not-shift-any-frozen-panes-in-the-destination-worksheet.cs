// Title: Move a cell range to another worksheet without altering frozen panes using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# move range to different worksheet keep freeze panes unchanged | how to copy a range and preserve frozen pane settings in a .NET workbook | reapply FreezePanes after moving data between worksheets with Aspose.Cells | C# Aspose.Cells copy range without shifting frozen rows and columns | preserve destination worksheet freeze panes when moving a range in Aspose.Cells
// Tags: move range between worksheets Aspose.Cells | preserve frozen panes after range copy | reapply FreezePanes API C# | copy range without shifting freeze panes | Aspose.Cells workbook freeze pane handling

using System;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace MoveRangePreserveFreezePanes
{
    // The example creates a workbook with source and destination worksheets, fills the source with data, sets frozen panes on the destination, copies the A1:B5 range to D5 on the destination, clears the original range to simulate a move, restores the previously captured FreezePanes settings, and saves the file as an XLSX document, ensuring the frozen panes remain unchanged.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook with two worksheets
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet srcSheet = workbook.Worksheets[0];
                srcSheet.Name = "Source";

                // Add a second worksheet that will receive the moved range
                int destIndex = workbook.Worksheets.Add();
                Worksheet destSheet = workbook.Worksheets[destIndex];
                destSheet.Name = "Destination";

                // -----------------------------------------------------------------
                // 2. Populate the source worksheet with sample data (A1:B5)
                // -----------------------------------------------------------------
                for (int row = 0; row < 5; row++)
                {
                    srcSheet.Cells[row, 0].PutValue($"R{row + 1}C1");
                    srcSheet.Cells[row, 1].PutValue($"R{row + 1}C2");
                }

                // -----------------------------------------------------------------
                // 3. Set frozen panes on the destination worksheet
                //    Freeze at cell C3 (row index 2, column index 2) with 2 rows
                //    and 2 columns frozen.
                // -----------------------------------------------------------------
                destSheet.FreezePanes("C3", 2, 2);

                // Capture the current freeze pane settings so we can restore them later
                bool hasFreeze = destSheet.GetFreezedPanes(out int freezeRow, out int freezeColumn,
                                                          out int frozenRows, out int frozenColumns);

                // -----------------------------------------------------------------
                // 4. Define the range to move (A1:B5) on the source sheet
                // -----------------------------------------------------------------
                AsposeRange srcRange = srcSheet.Cells.CreateRange("A1:B5");

                // -----------------------------------------------------------------
                // 5. Move (copy) the range to the destination worksheet at D5
                //    (row index 4, column index 3). Use a destination Range object.
                // -----------------------------------------------------------------
                try
                {
                    // Create a destination range with the same size as the source range
                    AsposeRange destRange = destSheet.Cells.CreateRange(4, 3, srcRange.RowCount, srcRange.ColumnCount);
                    // Copy the source range into the destination range
                    srcRange.Copy(destRange);
                }
                catch (Exception copyEx)
                {
                    Console.WriteLine("Error during range copy: " + copyEx.Message);
                    throw;
                }

                // Clear the original range to complete the "move" operation
                srcRange.Clear();

                // -----------------------------------------------------------------
                // 6. Re‑apply the frozen panes on the destination worksheet.
                //    This guarantees that the move operation has not altered the
                //    freeze configuration.
                // -----------------------------------------------------------------
                if (hasFreeze)
                {
                    destSheet.FreezePanes(freezeRow, freezeColumn, frozenRows, frozenColumns);
                }

                // -----------------------------------------------------------------
                // 7. Save the workbook to verify the result
                // -----------------------------------------------------------------
                string outFile = "MoveRangePreserveFreezePanes.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outFile}'.");
                Console.WriteLine("Frozen pane settings were preserved after moving the range.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
