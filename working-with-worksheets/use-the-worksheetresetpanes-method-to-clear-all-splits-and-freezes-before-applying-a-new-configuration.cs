using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // ------------------------------------------------------------
            // 1. Create a new workbook and get the first worksheet.
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            worksheet.Name = "DemoSheet";

            // ------------------------------------------------------------
            // 2. Fill the worksheet with sample data.
            // ------------------------------------------------------------
            for (int row = 0; row < 30; row++)
            {
                worksheet.Cells[row, 0].PutValue($"Item {row + 1}");
                worksheet.Cells[row, 1].PutValue(row * 10);
            }

            // ------------------------------------------------------------
            // 3. Apply an initial split and freeze configuration.
            // ------------------------------------------------------------
            worksheet.Split();                                 // Split the window.
            worksheet.FreezePanes(5, 3, 5, 3);                // Freeze at row 5, column 3.

            // Save the intermediate state so you can see the effect before reset.
            workbook.Save("BeforeReset.xlsx");
            Console.WriteLine("Saved workbook with initial split/freeze: BeforeReset.xlsx");

            // ------------------------------------------------------------
            // 4. Clear all splits and freezes.
            // ------------------------------------------------------------
            worksheet.RemoveSplit();                           // Remove any split.
            worksheet.FreezePanes(0, 0, 0, 0);                // Clear freeze panes.

            // Verify that the pane state is now Normal (no split/freeze).
            Console.WriteLine($"PaneState after clearing: {worksheet.PaneState}");

            // ------------------------------------------------------------
            // 5. Apply a new pane configuration after the reset.
            // ------------------------------------------------------------
            // Freeze panes at cell D10 with 2 frozen rows and 2 frozen columns.
            worksheet.FreezePanes("D10", 2, 2);

            // Save the final workbook.
            workbook.Save("AfterReset.xlsx");
            Console.WriteLine("Saved workbook after clearing panes and applying new configuration: AfterReset.xlsx");
        }
        catch (Exception ex)
        {
            // Any exception will be printed to the console – no failures are hidden.
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}