// Title: C# demo of inconsistent cell values when reading an XLSX workbook with Aspose.Cells without EnableMultiThreadedReading
// Common Searches: c# read excel cells in parallel with Aspose.Cells and get null values | why does Aspose.Cells return different values when multithreaded reading is disabled | how to enable EnableMultiThreadedReading in Aspose.Cells LoadOptions via reflection | example of detecting cell value mismatches in concurrent Aspose.Cells reads | performance differences between multithreaded and single‑threaded reading in Aspose.Cells
// Tags: Aspose.Cells parallel workbook read without EnableMultiThreadedReading | C# concurrent cell access inconsistency detection | LoadOptions reflection to set EnableMultiThreadedReading | multithreaded Excel data verification using Aspose.Cells | detect null or mismatched cell values in parallel read

using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Threading.Tasks;
using Aspose.Cells;

namespace AsposeCellsMultiThreadDemo
{
    // The sample creates a deterministic XLSX workbook, loads it with LoadOptions where the EnableMultiThreadedReading flag can be toggled via reflection, and then spawns multiple parallel tasks that each read a slice of rows from column A. It records any nulls, type mismatches, or value differences, demonstrating how disabling multithreaded reading can cause cell value inconsistencies in a concurrent scenario.
    class Program
    {
        // Path to the temporary workbook used for the demo
        private const string WorkbookPath = "sample.xlsx";

        // Number of rows/columns to generate – enough to make the test realistic
        private const int RowCount = 5000;
        private const int ColumnCount = 5;

        // Number of parallel readers
        private const int ReaderThreads = 8;

        static void Main(string[] args)
        {
            try
            {
                // Step 1 – create a workbook with deterministic data
                CreateSampleWorkbook();

                Console.WriteLine("=== Reading without MultiThreadReading (default) ===");
                RunConcurrentReadTest(enableMultiThreadReading: false);

                Console.WriteLine();
                Console.WriteLine("=== Reading with MultiThreadReading enabled ===");
                RunConcurrentReadTest(enableMultiThreadReading: true);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
            finally
            {
                // Clean up temporary file
                if (File.Exists(WorkbookPath))
                {
                    try
                    {
                        File.Delete(WorkbookPath);
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to delete temporary file: {ex.Message}");
                    }
                }
            }
        }

        private static void CreateSampleWorkbook()
        {
            try
            {
                var wb = new Workbook();
                var ws = wb.Worksheets[0];

                for (int r = 0; r < RowCount; r++)
                {
                    // Column A – expected value for verification
                    ws.Cells[r, 0].PutValue(r);

                    // Fill other columns with predictable data
                    for (int c = 1; c < ColumnCount; c++)
                    {
                        ws.Cells[r, c].PutValue($"R{r}C{c}");
                    }
                }

                wb.Save(WorkbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Sample workbook created with {RowCount} rows and {ColumnCount} columns.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating sample workbook: {ex.Message}");
                throw;
            }
        }

        /// <param name="enableMultiThreadReading">Whether to enable MultiThreadReading on load.</param>
        private static void RunConcurrentReadTest(bool enableMultiThreadReading)
        {
            if (!File.Exists(WorkbookPath))
            {
                Console.WriteLine("Workbook file not found. Skipping test.");
                return;
            }

            try
            {
                // Prepare load options
                var loadOptions = new LoadOptions(LoadFormat.Xlsx);

                // Attempt to set EnableMultiThreadedReading via reflection (property may not exist in some versions)
                try
                {
                    PropertyInfo prop = typeof(LoadOptions).GetProperty("EnableMultiThreadedReading",
                        BindingFlags.Public | BindingFlags.Instance);
                    if (prop != null && prop.CanWrite)
                    {
                        prop.SetValue(loadOptions, enableMultiThreadReading);
                    }
                }
                catch (Exception reflEx)
                {
                    Console.WriteLine($"Reflection error while setting multi‑threaded reading: {reflEx.Message}");
                }

                // Load the workbook once – this object will be shared across threads
                var wb = new Workbook(WorkbookPath, loadOptions);
                var ws = wb.Worksheets[0];
                var cells = ws.Cells;

                // Shared collection for inconsistencies
                var inconsistencies = new List<string>();
                var lockObj = new object();

                // Use Parallel.For to simulate concurrent readers
                var po = new ParallelOptions { MaxDegreeOfParallelism = ReaderThreads };
                Parallel.For(0, ReaderThreads, po, threadIndex =>
                {
                    // Each thread reads a distinct slice of rows to increase contention
                    int startRow = (RowCount / ReaderThreads) * threadIndex;
                    int endRow = (threadIndex == ReaderThreads - 1) ? RowCount : startRow + (RowCount / ReaderThreads);

                    for (int r = startRow; r < endRow; r++)
                    {
                        try
                        {
                            // Expected value is the row index stored in column A
                            int expected = r;
                            object actualObj = cells[r, 0].Value;

                            // Aspose.Cells may return null for a cell that hasn't been materialized yet
                            if (actualObj == null)
                            {
                                lock (lockObj)
                                {
                                    inconsistencies.Add($"Thread {threadIndex}: Row {r} – Value is NULL.");
                                }
                                continue;
                            }

                            // Convert to integer for comparison
                            int actual;
                            if (actualObj is int)
                                actual = (int)actualObj;
                            else if (actualObj is double)
                                actual = Convert.ToInt32((double)actualObj);
                            else if (!int.TryParse(actualObj.ToString(), out actual))
                            {
                                lock (lockObj)
                                {
                                    inconsistencies.Add($"Thread {threadIndex}: Row {r} – Unexpected type/value \"{actualObj}\".");
                                }
                                continue;
                            }

                            if (actual != expected)
                            {
                                lock (lockObj)
                                {
                                    inconsistencies.Add($"Thread {threadIndex}: Row {r} – Expected {expected}, got {actual}.");
                                }
                            }
                        }
                        catch (Exception ex)
                        {
                            lock (lockObj)
                            {
                                inconsistencies.Add($"Thread {threadIndex}: Row {r} – Exception: {ex.Message}");
                            }
                        }
                    }
                });

                // Report results
                if (inconsistencies.Count == 0)
                {
                    Console.WriteLine("No inconsistencies detected.");
                }
                else
                {
                    Console.WriteLine($"Detected {inconsistencies.Count} inconsistency(ies):");
                    for (int i = 0; i < Math.Min(20, inconsistencies.Count); i++)
                    {
                        Console.WriteLine(inconsistencies[i]);
                    }
                    if (inconsistencies.Count > 20)
                    {
                        Console.WriteLine($"...and {inconsistencies.Count - 20} more.");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during concurrent read test: {ex.Message}");
            }
        }
    }
}
