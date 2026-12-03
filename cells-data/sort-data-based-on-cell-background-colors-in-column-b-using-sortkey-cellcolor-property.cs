// Title: Sorting Excel worksheet rows by cell background color in column B using Aspose.Cells DataSorter (C#)
// Common Searches: C# Aspose.Cells sort rows by cell background color column B | Using Aspose.Cells DataSorter to order Excel rows based on cell color | Sort Excel data by cell color with Aspose.Cells in .NET | Aspose.Cells SortOnType.CellColor example for C# | How to sort a range in Excel by background color using Aspose.Cells API
// Tags: Aspose.Cells DataSorter SortOnType.CellColor C# | Excel row sorting by cell background color Aspose | C# sort worksheet range by cell color Aspose.Cells | DataSorter color based sorting Xlsx Aspose | Apply cell style and sort by color Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

// The example creates a workbook, fills columns A and B with items and category names, applies solid background colors to the category cells, defines a sort area covering both columns, adds a DataSorter key that sorts rows by the background color of column B using SortOnType.CellColor, executes the sort, and saves the result as SortedByCellColor.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Path to output file
            const string outputPath = "SortedByCellColor.xlsx";

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Sample data: Column A = Item, Column B = Category (colored)
            string[,] data = new string[,]
            {
                { "Item", "Category" },
                { "Apple",  "Red" },
                { "Banana", "Yellow" },
                { "Grape",  "Purple" },
                { "Lemon",  "Yellow" },
                { "Cherry", "Red" },
                { "Plum",   "Purple" }
            };

            // Populate the worksheet and apply background colors in column B
            for (int r = 0; r < data.GetLength(0); r++)
            {
                // Column A values
                cells[r, 0].PutValue(data[r, 0]);

                // Column B values (category name)
                cells[r, 1].PutValue(data[r, 1]);

                // Skip header row for coloring
                if (r == 0) continue;

                // Apply background color based on category text
                Color bgColor = data[r, 1] switch
                {
                    "Red"    => Color.Red,
                    "Yellow" => Color.Yellow,
                    "Purple" => Color.Purple,
                    _        => Color.White
                };

                Style style = workbook.CreateStyle();
                style.ForegroundColor = bgColor;
                style.Pattern = BackgroundType.Solid;
                cells[r, 1].SetStyle(style);
            }

            // Define the range to sort (including header row)
            CellArea sortArea = new CellArea
            {
                StartRow = 0,
                EndRow = data.GetLength(0) - 1,
                StartColumn = 0,
                EndColumn = 1   // only columns A and B are relevant
            };

            // Configure the DataSorter to sort by the background color of column B (index 1)
            DataSorter sorter = workbook.DataSorter;
            sorter.AddKey(1, SortOnType.CellColor, SortOrder.Ascending, null);

            // Perform the sort
            sorter.Sort(cells, sortArea);

            // Save the result
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'. Data has been sorted by cell background color in column B.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
