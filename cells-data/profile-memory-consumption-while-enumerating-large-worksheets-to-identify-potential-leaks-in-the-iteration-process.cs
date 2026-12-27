using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace AsposeCellsMemoryProfiling
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the large Excel file
                string filePath = @"C:\Data\LargeWorkbook.xlsx";

                // Ensure the file exists to avoid FileNotFoundException
                if (!File.Exists(filePath))
                {
                    Console.WriteLine($"Error: File not found at '{filePath}'.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(filePath);

                // Force a full garbage collection to get a clean baseline
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();

                // Record baseline memory usage (in bytes)
                long baselineMemory = GC.GetTotalMemory(forceFullCollection: true);
                Console.WriteLine($"Baseline memory: {baselineMemory / (1024 * 1024)} MB");

                // List to store memory usage snapshots
                List<long> memorySnapshots = new List<long>();

                // Stopwatch to measure iteration time (optional)
                Stopwatch sw = Stopwatch.StartNew();

                // Iterate through each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Get the used range to limit iteration to actual data
                    AsposeRange usedRange = sheet.Cells.MaxDisplayRange;

                    // If the worksheet is empty, skip it
                    if (usedRange == null)
                    {
                        continue;
                    }

                    // Determine start/end rows and columns from the Range object
                    int startRow = usedRange.FirstRow;
                    int endRow = usedRange.FirstRow + usedRange.RowCount - 1;
                    int startCol = usedRange.FirstColumn;
                    int endCol = usedRange.FirstColumn + usedRange.ColumnCount - 1;

                    // Enumerate rows within the used range
                    for (int row = startRow; row <= endRow; row++)
                    {
                        // Enumerate columns within the used range
                        for (int col = startCol; col <= endCol; col++)
                        {
                            // Access the cell (this is the operation we want to profile)
                            Cell cell = sheet.Cells[row, col];
                            // Example read operation (no modification to avoid side effects)
                            var value = cell.Value;
                        }

                        // After processing each 10,000 rows, capture memory usage
                        if ((row - startRow + 1) % 10000 == 0)
                        {
                            long currentMemory = GC.GetTotalMemory(forceFullCollection: false);
                            memorySnapshots.Add(currentMemory);
                            Console.WriteLine($"Rows processed: {row - startRow + 1}, Memory: {currentMemory / (1024 * 1024)} MB");
                        }
                    }
                }

                sw.Stop();
                Console.WriteLine($"Total iteration time: {sw.Elapsed}");

                // Analyze memory snapshots to detect potential leaks
                Console.WriteLine("\nMemory usage snapshots (in MB):");
                for (int i = 0; i < memorySnapshots.Count; i++)
                {
                    long diff = memorySnapshots[i] - baselineMemory;
                    Console.WriteLine($"Snapshot {i + 1}: {memorySnapshots[i] / (1024 * 1024)} MB (Δ {diff / (1024 * 1024)} MB)");
                }

                // Optional: Save the workbook if any changes were made (using the provided save rule)
                // workbook.Save(@"C:\Data\LargeWorkbook_Processed.xlsx");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}