// Title: Calculate the total number of cells in range B2:E7 after populating it with data using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# get total cells in range B2:E7 | How to retrieve row and column counts of a specific range with Aspose.Cells .NET | C# Aspose.Cells calculate cell count after filling a range with values | Determine number of cells in Excel range B2:E7 using Aspose.Cells API | Create a range and count its cells programmatically with Aspose.Cells in C#
// Tags: Aspose.Cells calculate range cell count | C# Aspose.Cells create range B2:E7 | Aspose.Cells get rowcount columncount | Aspose.Cells populate range with values | Aspose.Cells save workbook as xlsx

using System;
using Aspose.Cells;

namespace AsposeCellsRangeCellCount
{
    // The example creates a new workbook, fills cells B2:E7 with sample numeric data, creates an Aspose.Cells.Range for that address, reads the RowCount (6) and ColumnCount (4), multiplies them to obtain the total cell count (24), prints the results, and saves the workbook as RangeCellCountDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Populate sample data in the range B2:E7 (rows 2‑7, columns B‑E)
                // Row and column indices are zero‑based, so B2 is (1,1) and E7 is (6,4)
                for (int row = 1; row <= 6; row++)          // rows 2 to 7
                {
                    for (int col = 1; col <= 4; col++)      // columns B to E
                    {
                        cells[row, col].PutValue(row * 10 + col);
                    }
                }

                // Create a Range object that represents B2:E7
                // Use fully qualified name to avoid conflict with System.Range
                Aspose.Cells.Range range = cells.CreateRange("B2:E7");

                // Retrieve row and column counts
                int rowCount = range.RowCount;          // Expected: 6 rows (2‑7)
                int columnCount = range.ColumnCount;    // Expected: 4 columns (B‑E)

                // Calculate total cell count
                int totalCellCount = rowCount * columnCount;

                // Output the results
                Console.WriteLine($"Range address: {range.Address}");
                Console.WriteLine($"Rows in range: {rowCount}");
                Console.WriteLine($"Columns in range: {columnCount}");
                Console.WriteLine($"Total cell count in range B2:E7: {totalCellCount}");

                // Save the workbook to verify the data
                string outputPath = "RangeCellCountDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
