// Title: Compute the total number of cells in a merged range A1:C3 using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells how to get total cells of merged range A1:C3 | Aspose.Cells calculate merged range size after calling Merge() | retrieve RowCount and ColumnCount of a merged range with Aspose.Cells | determine number of cells covered by a merged Excel range using Aspose.Cells API | programmatically count cells in a merged range in .NET with Aspose.Cells
// Tags: Aspose.Cells Merge() RowCount ColumnCount usage | C# create and merge range Aspose.Cells example | calculate cells in merged Excel area Aspose.Cells | Aspose.Cells save workbook with merged cells | Aspose.Cells range manipulation and size calculation

using System;
using Aspose.Cells;

// The example creates a new workbook, defines the range A1:C3, merges it with the Merge() method, and then uses the merged range's RowCount and ColumnCount properties (both 3) to compute the total cell count (9). It writes a value into the merged cell, saves the workbook as MergedRangeDemo.xlsx, and demonstrates how to determine the size of a merged range programmatically.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Define the range A1:C3 (use fully qualified type to avoid ambiguity with System.Range)
            Aspose.Cells.Range mergedRange = cells.CreateRange("A1", "C3");

            // Perform the merge operation
            mergedRange.Merge();

            // After merging, RowCount and ColumnCount still represent the original span
            int rowCount = mergedRange.RowCount;       // Expected: 3
            int columnCount = mergedRange.ColumnCount; // Expected: 3
            int totalCells = rowCount * columnCount;   // Expected: 9

            Console.WriteLine($"Merged range A1:C3 spans {rowCount} rows and {columnCount} columns.");
            Console.WriteLine($"Total number of cells in the merged range: {totalCells}");

            // Optionally place a value in the merged cell to illustrate the result
            mergedRange[0, 0].PutValue($"Merged {totalCells} cells");

            // Save the workbook to verify the merge visually (optional)
            string outputPath = "MergedRangeDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
