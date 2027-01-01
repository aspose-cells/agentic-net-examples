using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Give the worksheet an initial name
            worksheet.Name = "OriginalSheet";

            // Populate some cells (optional, just to have visible data)
            worksheet.Cells["A1"].PutValue("Header");
            worksheet.Cells["A2"].PutValue("Data");

            // Freeze panes at cell C3 (row index 2, column index 2) with 2 frozen rows and 2 frozen columns
            // Parameters: row, column, freezedRows, freezedColumns
            worksheet.FreezePanes(2, 2, 2, 2);

            // Capture freeze pane information before renaming
            int rowBefore, colBefore, frozenRowsBefore, frozenColsBefore;
            bool hasFreezeBefore = worksheet.GetFreezedPanes(out rowBefore, out colBefore, out frozenRowsBefore, out frozenColsBefore);
            Console.WriteLine("Before rename:");
            Console.WriteLine($"  HasFreeze: {hasFreezeBefore}");
            Console.WriteLine($"  Freeze start cell row: {rowBefore}, column: {colBefore}");
            Console.WriteLine($"  Frozen rows: {frozenRowsBefore}, frozen columns: {frozenColsBefore}");

            // Rename the worksheet
            worksheet.Name = "RenamedSheet";

            // Capture freeze pane information after renaming
            int rowAfter, colAfter, frozenRowsAfter, frozenColsAfter;
            bool hasFreezeAfter = worksheet.GetFreezedPanes(out rowAfter, out colAfter, out frozenRowsAfter, out frozenColsAfter);
            Console.WriteLine("After rename:");
            Console.WriteLine($"  HasFreeze: {hasFreezeAfter}");
            Console.WriteLine($"  Freeze start cell row: {rowAfter}, column: {colAfter}");
            Console.WriteLine($"  Frozen rows: {frozenRowsAfter}, frozen columns: {frozenColsAfter}");

            // Verify that the freeze state is unchanged
            bool freezeUnchanged = hasFreezeBefore == hasFreezeAfter &&
                                   rowBefore == rowAfter &&
                                   colBefore == colAfter &&
                                   frozenRowsBefore == frozenRowsAfter &&
                                   frozenColsBefore == frozenColsAfter;

            Console.WriteLine($"Freeze state unchanged after rename: {freezeUnchanged}");

            // Save the workbook to verify the result manually if needed
            string outputPath = "RenameWorksheetFreezeDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }
}