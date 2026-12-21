// Title: Profiling CPU usage and per‑row execution time during large worksheet iteration using Aspose.Cells for .NET
// Common Searches: measure CPU time while looping through rows in an Excel file with Aspose.Cells C# | profile per‑row processing performance of a large worksheet using Aspose.Cells .NET | detect slow rows in an Excel worksheet by timing cell access with Aspose.Cells | export row‑by‑row timing data to CSV after iterating a workbook in C# | benchmark Aspose.Cells cell enumeration for performance bottlenecks
// Tags: cpu profiling Aspose.Cells worksheet iteration | per‑row timing Aspose.Cells .NET | performance bottleneck detection Excel cell enumeration | export row timings to CSV Aspose.Cells | measure processor time during Excel data traversal

using System;
using System.Collections.Generic;
using System.Diagnostics;
using Aspose.Cells;

namespace WorksheetCpuProfiler
{
    // Loads an Excel workbook with Aspose.Cells, determines the actual used range, then iterates through each cell row‑by‑row while capturing both wall‑clock and process CPU time. It records elapsed ticks per row, computes average, maximum, and minimum timings, flags rows that exceed twice the average duration, and writes detailed per‑row timing data to a CSV file for further analysis.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length != 1)
            {
                Console.WriteLine("Usage: WorksheetCpuProfiler <path-to-excel-file>");
                return;
            }

            string filePath = args[0];
            try
            {
                ProfileWorksheet(filePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Fatal error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Loads the workbook, iterates over all used cells of the first worksheet,
        /// and measures CPU time and wall‑clock time to expose bottlenecks.
        /// </summary>
        static void ProfileWorksheet(string filePath)
        {
            // Verify file existence early
            if (!System.IO.File.Exists(filePath))
                throw new System.IO.FileNotFoundException($"File not found: {filePath}");

            // Load workbook (Aspose.Cells automatically detects format)
            Console.WriteLine($"Loading workbook \"{filePath}\" ...");
            var loadStopwatch = Stopwatch.StartNew();
            Workbook workbook = new Workbook(filePath);
            loadStopwatch.Stop();
            Console.WriteLine($"Workbook loaded in {loadStopwatch.ElapsedMilliseconds} ms.");

            // Use the first worksheet for profiling
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Determine the used range. Using MaxRow/MaxColumn gives the absolute limits,
            // but iterating over the entire sheet (e.g., 1M rows) is wasteful.
            // We'll use the actual used range to keep the demo realistic.
            int maxRow = cells.MaxDataRow;      // -1 if no data
            int maxColumn = cells.MaxDataColumn; // -1 if no data

            if (maxRow < 0 || maxColumn < 0)
            {
                Console.WriteLine("Worksheet contains no data. Exiting.");
                return;
            }

            Console.WriteLine($"Data range: rows 0..{maxRow}, columns 0..{maxColumn}");

            // Prepare structures for profiling
            var rowTimings = new List<long>(maxRow + 1);
            var process = Process.GetCurrentProcess();

            // Capture CPU time before iteration
            TimeSpan cpuStart = process.TotalProcessorTime;
            var totalStopwatch = Stopwatch.StartNew();

            // Iterate row by row
            for (int row = 0; row <= maxRow; row++)
            {
                var rowStopwatch = Stopwatch.StartNew();

                for (int col = 0; col <= maxColumn; col++)
                {
                    // Access the cell – this is the operation we want to profile.
                    // Using the indexer returns a Cell object; we simply read its value.
                    // In a real scenario you might perform calculations, formatting, etc.
                    Cell cell = cells[row, col];
                    var value = cell.Value; // Force evaluation; could be null.
                }

                rowStopwatch.Stop();
                rowTimings.Add(rowStopwatch.ElapsedTicks);
            }

            totalStopwatch.Stop();
            TimeSpan cpuEnd = process.TotalProcessorTime;

            // Convert ticks to milliseconds (Stopwatch.Frequency ticks per second)
            double tickToMs = 1000.0 / Stopwatch.Frequency;

            // Summarize results
            Console.WriteLine();
            Console.WriteLine("=== Profiling Summary ===");
            Console.WriteLine($"Total wall‑clock time: {totalStopwatch.ElapsedMilliseconds} ms");
            Console.WriteLine($"Total CPU time (process): {(cpuEnd - cpuStart).TotalMilliseconds:F2} ms");
            Console.WriteLine($"Rows processed: {maxRow + 1}");
            Console.WriteLine($"Average time per row: {rowTimings.Average() * tickToMs:F3} ms");
            Console.WriteLine($"Maximum time for a single row: {rowTimings.Max() * tickToMs:F3} ms");
            Console.WriteLine($"Minimum time for a single row: {rowTimings.Min() * tickToMs:F3} ms");

            // Identify slow rows (e.g., > 2× average)
            double avgTicks = rowTimings.Average();
            double thresholdTicks = avgTicks * 2.0;
            var slowRows = new List<int>();
            for (int i = 0; i < rowTimings.Count; i++)
            {
                if (rowTimings[i] > thresholdTicks)
                    slowRows.Add(i);
            }

            if (slowRows.Count > 0)
            {
                Console.WriteLine();
                Console.WriteLine($"Rows exceeding 2× average time ({slowRows.Count} rows):");
                foreach (int r in slowRows)
                {
                    Console.WriteLine($"  Row {r}: {rowTimings[r] * tickToMs:F3} ms");
                }
            }
            else
            {
                Console.WriteLine();
                Console.WriteLine("No rows exceeded the 2× average time threshold.");
            }

            // Optional: write detailed per‑row timings to a CSV for external analysis
            string csvPath = System.IO.Path.ChangeExtension(filePath, ".rowtimings.csv");
            using (var writer = new System.IO.StreamWriter(csvPath))
            {
                writer.WriteLine("Row,TimeMs");
                for (int i = 0; i < rowTimings.Count; i++)
                {
                    writer.WriteLine($"{i},{rowTimings[i] * tickToMs:F3}");
                }
            }
            Console.WriteLine($"Per‑row timing data saved to: {csvPath}");
        }
    }
}
