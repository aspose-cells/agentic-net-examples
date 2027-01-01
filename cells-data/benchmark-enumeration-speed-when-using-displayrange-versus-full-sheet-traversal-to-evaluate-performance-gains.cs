// Title: Benchmark cell enumeration speed in Aspose.Cells: full worksheet loop vs used‑area (DisplayRange) traversal in C#
// Common Searches: how to compare full sheet iteration and used range iteration performance in Aspose.Cells C# | Aspose.Cells C# benchmark iterating over all cells versus Cells.MaxDataRow and MaxDataColumn | measure enumeration time of Excel cells using Aspose.Cells DisplayRange in .NET | performance test for cell traversal with workbook Settings.MaxRow and MaxColumn in Aspose.Cells | speedup factor of used‑area traversal compared to full worksheet loop in Aspose.Cells
// Tags: cell enumeration performance Aspose.Cells | full worksheet traversal Aspose.Cells C# | used‑area iteration Aspose.Cells | DisplayRange vs full sheet loop Aspose.Cells | benchmarking cell iteration .NET

using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;

// Creates a 5,000‑row by 50‑column workbook, saves it, then measures the time required to iterate over every possible cell up to the format’s maximum row/column (capped at 200 M checks) versus iterating only over the actual used range obtained via Cells.MaxDataRow/MaxDataColumn, and outputs the elapsed seconds for each loop along with the speed‑up factor.
class Program
{
    static void Main()
    {
        try
        {
            // Path to a temporary workbook file (will be created in the current directory)
            const string fileName = "BenchmarkWorkbook.xlsx";

            // Create a workbook and fill it with a sizable amount of data
            using (Workbook workbook = new Workbook())
            {
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Define the size of the test data
                const int testRows = 5000;   // number of rows with data
                const int testCols = 50;     // number of columns with data

                Console.WriteLine($"Generating test data: {testRows} rows x {testCols} columns...");
                for (int r = 0; r < testRows; r++)
                {
                    for (int c = 0; c < testCols; c++)
                    {
                        cells[r, c].PutValue($"R{r}C{c}");
                    }
                }

                // Save the workbook (optional, just to have a physical file)
                workbook.Save(fileName, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved as '{fileName}'.\n");

                // -----------------------------------------------------------------
                // Benchmark 1: Full sheet traversal (using workbook's maximum limits)
                // -----------------------------------------------------------------
                int maxRow = workbook.Settings.MaxRow;       // maximum row index supported by the format
                int maxCol = workbook.Settings.MaxColumn;    // maximum column index supported by the format

                Stopwatch swFull = Stopwatch.StartNew();
                long fullCount = 0;

                // Cap the iteration to avoid excessive runtime for very large sheets
                const long safeIterationCap = 200_000_000; // 200 million cell checks max

                for (int r = 0; r <= maxRow && fullCount < safeIterationCap; r++)
                {
                    for (int c = 0; c <= maxCol && fullCount < safeIterationCap; c++)
                    {
                        Cell cell = cells[r, c];
                        // Treat a cell as non‑empty when it holds a value
                        if (cell.Value != null)
                        {
                            // Simulate a lightweight operation (e.g., reading the string value)
                            string val = cell.StringValue;
                            // Prevent compiler optimizations
                            if (val == null) Console.Write("");
                        }
                        fullCount++;
                    }
                }
                swFull.Stop();

                Console.WriteLine("Full sheet traversal:");
                Console.WriteLine($"  Cells examined (capped): {fullCount:N0}");
                Console.WriteLine($"  Elapsed time: {swFull.Elapsed.TotalSeconds:F3} seconds\n");

                // -----------------------------------------------------------------
                // Benchmark 2: Used‑area traversal (based on actual data bounds)
                // -----------------------------------------------------------------
                int dataMaxRow = cells.MaxDataRow;      // last row that contains data
                int dataMaxCol = cells.MaxDataColumn;   // last column that contains data

                // If there is no data, MaxDataRow/Column return -1; handle that case.
                if (dataMaxRow < 0 || dataMaxCol < 0)
                {
                    Console.WriteLine("No data found in the worksheet. Exiting benchmark.");
                    return;
                }

                Stopwatch swRange = Stopwatch.StartNew();
                long rangeCount = 0;

                for (int r = 0; r <= dataMaxRow; r++)
                {
                    for (int c = 0; c <= dataMaxCol; c++)
                    {
                        Cell cell = cells[r, c];
                        if (cell.Value != null)
                        {
                            string val = cell.StringValue;
                            if (val == null) Console.Write("");
                        }
                        rangeCount++;
                    }
                }
                swRange.Stop();

                Console.WriteLine("Used‑area traversal:");
                Console.WriteLine($"  Cells examined: {rangeCount:N0}");
                Console.WriteLine($"  Elapsed time: {swRange.Elapsed.TotalSeconds:F3} seconds\n");

                // -----------------------------------------------------------------
                // Summary
                // -----------------------------------------------------------------
                double speedup = swFull.Elapsed.TotalMilliseconds / swRange.Elapsed.TotalMilliseconds;
                Console.WriteLine($"Speedup factor (full / range): {speedup:F2}x");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
