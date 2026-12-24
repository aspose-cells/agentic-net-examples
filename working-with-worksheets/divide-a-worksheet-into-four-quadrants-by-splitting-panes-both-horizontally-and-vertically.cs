using System;
using Aspose.Cells;

namespace SplitWorksheetIntoQuadrants
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet and give it a friendly name
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Quadrants";

                // Populate sample data so the split effect is visible
                for (int row = 0; row < 100; row++)
                {
                    for (int col = 0; col < 20; col++)
                    {
                        sheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                    }
                }

                // ------------------------------------------------------------
                // Split the worksheet both horizontally and vertically.
                // ------------------------------------------------------------
                // Enable split view.
                sheet.Split();

                // NOTE: In recent versions of Aspose.Cells the split position
                // is controlled via the FirstVisibleRow and FirstVisibleColumn
                // properties. Setting these values defines where the split
                // occurs (the rows/columns before the split remain visible in
                // the top/left panes).
                sheet.FirstVisibleRow = 20;      // rows 0‑20 stay in the top pane
                sheet.FirstVisibleColumn = 5;    // columns 0‑5 stay in the left pane

                // Optional: Verify the split settings via GetPanes()
                PaneCollection panes = sheet.GetPanes();
                Console.WriteLine("Split information:");
                Console.WriteLine($"  First visible row of bottom pane : {panes.FirstVisibleRowOfBottomPane}");
                Console.WriteLine($"  First visible column of right pane: {panes.FirstVisibleColumnOfRightPane}");
                Console.WriteLine($"  Horizontal split position (row): {sheet.FirstVisibleRow}");
                Console.WriteLine($"  Vertical split position (column): {sheet.FirstVisibleColumn}");

                // Save the workbook
                string outputPath = "WorksheetFourQuadrants.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}