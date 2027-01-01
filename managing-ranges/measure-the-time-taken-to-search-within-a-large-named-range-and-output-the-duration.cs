// Title: How to measure the execution time of searching a string in a large named range with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells measure time to find a value in a named range | benchmark cell search performance in a large Excel range using Aspose.Cells | how long does a string lookup take in a 10,000‑row named range with Aspose.Cells | profile Aspose.Cells search speed for large worksheets in .NET | using Stopwatch to time named range lookup in Aspose.Cells C#
// Tags: Aspose.Cells named range lookup performance | C# Stopwatch profiling Aspose.Cells search | large Excel range cell search benchmark | measure cell search duration .NET | Aspose.Cells performance testing Xlsx

using System;
using System.Diagnostics;
using Aspose.Cells;

namespace AsposeCellsSearchTiming
{
    // The example creates a workbook with 10,000 rows and 50 columns, fills each cell with sample data, places a unique target string in the last cell, defines a named range covering the entire area, and uses a System.Diagnostics.Stopwatch to time how long it takes to locate the target by iterating through the range. It outputs the found cell address, the elapsed milliseconds, and saves the workbook as an Xlsx file.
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

                // Define size of the large range
                const int totalRows = 10000;   // 10,000 rows
                const int totalCols = 50;      // 50 columns

                // Populate the worksheet with sample data
                // We'll put a unique value at the very last cell to make the search worst‑case
                string targetValue = "TARGET_VALUE_12345";

                for (int row = 0; row < totalRows; row++)
                {
                    for (int col = 0; col < totalCols; col++)
                    {
                        // For demonstration, fill most cells with a generic string
                        cells[row, col].PutValue($"R{row}_C{col}");
                    }
                }

                // Place the target value at the last cell of the range
                cells[totalRows - 1, totalCols - 1].PutValue(targetValue);

                // Create a named range that covers the entire populated area
                string rangeAddress = $"A1:{CellsHelper.ColumnIndexToName(totalCols - 1)}{totalRows}";
                Aspose.Cells.Range largeRange = workbook.Worksheets.CreateRange(rangeAddress, 0);
                largeRange.Name = "LargeRange";

                // Measure the time taken to search for the target value within the named range
                Stopwatch sw = new Stopwatch();
                sw.Start();

                Cell foundCell = null;
                for (int r = largeRange.FirstRow; r < largeRange.FirstRow + largeRange.RowCount; r++)
                {
                    for (int c = largeRange.FirstColumn; c < largeRange.FirstColumn + largeRange.ColumnCount; c++)
                    {
                        Cell current = cells[r, c];
                        if (current.Type == CellValueType.IsString && current.StringValue == targetValue)
                        {
                            foundCell = current;
                            break;
                        }
                    }
                    if (foundCell != null) break;
                }

                sw.Stop();

                // Output results
                if (foundCell != null)
                {
                    Console.WriteLine($"Value \"{targetValue}\" found at address {foundCell.Name}.");
                }
                else
                {
                    Console.WriteLine($"Value \"{targetValue}\" not found in the named range.");
                }

                Console.WriteLine($"Search duration: {sw.Elapsed.TotalMilliseconds} ms ({sw.Elapsed})");

                // Optionally, save the workbook to verify the data (not required for timing)
                try
                {
                    workbook.Save("LargeNamedRangeSearchResult.xlsx", SaveFormat.Xlsx);
                    Console.WriteLine("Workbook saved as LargeNamedRangeSearchResult.xlsx");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error saving workbook: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}
