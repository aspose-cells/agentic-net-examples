using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Demo";

            // Populate the sheet with sample data (100 rows, 5 columns)
            for (int row = 0; row < 100; row++)
            {
                for (int col = 0; col < 5; col++)
                {
                    string cellName = CellsHelper.CellIndexToName(row, col);
                    sheet.Cells[cellName].PutValue($"R{row + 1}C{col + 1}");
                }
            }

            // 1. Split the window horizontally at row 20 (so the top pane shows rows 1‑20)
            // The Split method without parameters creates a split at the current active cell.
            // We'll move the active cell to the split point first.
            sheet.ActiveCell = "A21"; // Row 21 (zero‑based index 20) will be the first row of the bottom pane
            sheet.Split();

            // 2. Freeze the top rows (first 3 rows) in the top pane.
            // FreezePanes(string cellName, int freezedRows, int freezedColumns)
            // Freezing at "A4" with 3 frozen rows means rows 1‑3 stay visible while scrolling.
            sheet.FreezePanes("A4", 3, 0);

            // Optional: set the first visible row/column for the bottom pane to demonstrate navigation
            sheet.FirstVisibleRow = 20; // start bottom pane view at row 21
            sheet.FirstVisibleColumn = 0;

            // Save the workbook
            string outputPath = "SplitAndFreezeDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            Console.WriteLine("The worksheet now has:");
            Console.WriteLine("- A split view (top pane rows 1‑20, bottom pane rows 21‑100).");
            Console.WriteLine("- The top 3 rows frozen in the top pane for easy navigation.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}