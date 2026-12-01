// Title: Sort Excel rows by cell background color in column U with Aspose.Cells for .NET, placing empty cells first
// Common Searches: asp.net sort worksheet rows by cell fill color in a specific column using Aspose.Cells | c# Aspose.Cells DataSorter sort column U by background color treating blank cells as lowest | how to sort Excel data by cell color with empty cells first using Aspose.Cells .NET | using Aspose.Cells to order rows based on cell background color in column 21 | C# example for sorting rows on cell color while handling empty cells in Excel
// Tags: Aspose.Cells DataSorter cell color sorting | C# sort Excel rows by background fill | column U color based sorting .NET | handle empty cells in color sort Aspose.Cells | Excel Xlsx background color sort using Aspose

using System;
using System.Drawing;
using Aspose.Cells;

// The example loads an XLSX workbook, defines the used range, and uses Aspose.Cells' DataSorter to add a sort key on column U (index 20) that orders rows by cell background color in ascending order. Empty cells are represented by white, ensuring they appear first. The sorted range is then saved to a new file.
class Program
{
    static void Main(string[] args)
    {
        // Path to the input workbook. Adjust the path as needed.
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        try
        {
            // Load the workbook.
            Workbook workbook = new Workbook(inputPath);
            Worksheet worksheet = workbook.Worksheets[0];

            // Determine the used range of the worksheet.
            int startRow = 0; // assuming header at row 0; change if needed
            int endRow = worksheet.Cells.MaxDataRow;
            int totalRows = endRow - startRow + 1;

            int startColumn = 0;
            int totalColumns = worksheet.Cells.MaxDataColumn + 1; // include all columns with data

            // Column U is the 21st column (zero‑based index 20).
            const int columnUIndex = 20;

            // Configure the DataSorter.
            DataSorter sorter = workbook.DataSorter;
            sorter.Clear(); // Ensure no previous keys remain.

            // Add a sort key on column U based on cell background color.
            // Empty cells (no fill) are treated as the lowest priority.
            // We achieve this by specifying a custom color (White) that will be
            // considered lower than any other fill color when sorting ascending.
            sorter.AddKey(columnUIndex, SortOnType.CellColor, SortOrder.Ascending, Color.White);

            // Perform the sort on the defined range.
            sorter.Sort(worksheet.Cells, startRow, startColumn, totalRows, totalColumns);

            // Save the sorted workbook.
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Sorting completed. Output saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during processing:");
            Console.WriteLine(ex.Message);
        }
    }
}
