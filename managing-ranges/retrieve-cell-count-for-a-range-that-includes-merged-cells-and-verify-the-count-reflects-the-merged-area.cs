using System;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace AsposeCellsRangeMergedCellCount
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (in-memory)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Define and merge the range B2:D4 (3 rows x 3 columns)
                AsposeRange mergeRange = worksheet.Cells.CreateRange("B2", "D4");
                mergeRange.Merge();

                // Verify that the top-left cell reports as merged
                bool isMerged = worksheet.Cells["B2"].IsMerged;
                Console.WriteLine($"Cell B2 IsMerged: {isMerged}");

                // Create a range that exactly covers the merged area
                AsposeRange targetRange = worksheet.Cells.CreateRange("B2", "D4");

                // Retrieve dimensions and calculate cell count
                int rowCount = targetRange.RowCount;          // Expected: 3
                int columnCount = targetRange.ColumnCount;    // Expected: 3
                int cellCount = rowCount * columnCount;       // Expected: 9

                Console.WriteLine($"Range \"{targetRange.RefersTo}\" dimensions: {rowCount} rows x {columnCount} columns");
                Console.WriteLine($"Calculated cell count (rows * columns): {cellCount}");

                // Verify that the count reflects the merged area
                if (cellCount == 9)
                {
                    Console.WriteLine("Verification succeeded: Cell count correctly reflects the merged area.");
                }
                else
                {
                    Console.WriteLine($"Verification failed: Expected cell count 9, but got {cellCount}.");
                }

                // Optionally, save the workbook to inspect the merged cells visually
                // workbook.Save("MergedRangeDemo.xlsx", SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}