using System;
using System.Drawing;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Sample data (A column = Item, B column = Category with background colors)
            string[] items = { "Apple", "Banana", "Cherry", "Date", "Elderberry", "Fig", "Grape" };
            Color[] colors = { Color.LightGreen, Color.LightGreen, Color.LightBlue, Color.LightBlue, Color.LightCoral, Color.LightCoral, Color.LightYellow };

            // Header
            cells["A1"].PutValue("Item");
            cells["B1"].PutValue("Category");

            // Fill rows starting from row 2 (index 1)
            for (int i = 0; i < items.Length; i++)
            {
                int row = i + 1; // zero‑based index
                cells[row, 0].PutValue(items[i]);   // Column A
                cells[row, 1].PutValue("Group");    // Column B (value not used for sorting)

                // Apply background color to the cell in column B
                Style style = workbook.CreateStyle();
                style.ForegroundColor = colors[i];          // use System.Drawing.Color directly
                style.Pattern = BackgroundType.Solid;
                cells[row, 1].SetStyle(style);
            }

            // Define the range to sort (including header)
            CellArea sortArea = new CellArea
            {
                StartRow = 0,
                EndRow = items.Length, // includes header row
                StartColumn = 0,
                EndColumn = 1 // only columns A and B
            };

            // Configure the DataSorter to sort by the background color of column B (index 1)
            DataSorter sorter = workbook.DataSorter;
            sorter.AddKey(1, SortOnType.CellColor, SortOrder.Ascending, null);

            // Perform the sort
            sorter.Sort(cells, sortArea);

            // Save the result
            string outFile = "SortedByCellColor.xlsx";
            workbook.Save(outFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outFile}'. Data sorted by column B cell background colors.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error: " + ex.Message);
        }
    }
}