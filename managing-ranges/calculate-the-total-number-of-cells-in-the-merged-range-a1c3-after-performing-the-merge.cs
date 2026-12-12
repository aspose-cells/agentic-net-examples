// Title: Calculate total cells in a merged A1:C3 range using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# count cells in merged range A1:C3 | How to get total number of cells after merging a range with Aspose.Cells | Use RowCount and ColumnCount on a merged range in Aspose.Cells .NET | C# Aspose.Cells calculate size of merged Excel area | Determine cell count of merged range programmatically with Aspose.Cells
// Tags: Aspose.Cells merged range cell count | RowCount ColumnCount properties Aspose.Cells | calculate merged area size .NET | Excel range merge Aspose.Cells example

using System;
using Aspose.Cells;

namespace MergedRangeCellCount
{
    // The example creates a workbook, defines the range A1:C3, merges it, and then uses the Range's RowCount and ColumnCount properties to compute the total number of cells (rows × columns). It outputs the merged range reference, row count, column count, and total cell count, and saves the workbook as MergedRangeDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Create the range A1:C3 (use fully qualified type to avoid ambiguity with System.Range)
                Aspose.Cells.Range mergeRange = worksheet.Cells.CreateRange("A1", "C3");

                // Perform the merge
                mergeRange.Merge();

                // Calculate total cells in the merged range
                int totalRows = mergeRange.RowCount;
                int totalColumns = mergeRange.ColumnCount;
                int totalCells = totalRows * totalColumns;

                // Output the result
                Console.WriteLine($"Merged range: {mergeRange.RefersTo}");
                Console.WriteLine($"Rows in merged range: {totalRows}");
                Console.WriteLine($"Columns in merged range: {totalColumns}");
                Console.WriteLine($"Total number of cells in merged range A1:C3: {totalCells}");

                // Save the workbook to verify the merge visually
                string outputPath = "MergedRangeDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
