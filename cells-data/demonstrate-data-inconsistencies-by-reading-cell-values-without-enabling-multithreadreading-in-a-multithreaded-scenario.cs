using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.IO;
using System.Threading.Tasks;
using Aspose.Cells;

class Program
{
    // Path to the temporary workbook used for the demo
    private const string WorkbookPath = "DemoData.xlsx";

    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a sample workbook with deterministic data
            // -----------------------------------------------------------------
            CreateSampleWorkbook();

            // -----------------------------------------------------------------
            // 2. Load the workbook and run the concurrent read test
            // -----------------------------------------------------------------
            Console.WriteLine("=== Running concurrent read test (no explicit threading option) ===");
            Workbook wb = LoadWorkbookSafely(WorkbookPath);
            RunConcurrentReadTest(wb);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Unexpected error: {ex.Message}");
        }
        finally
        {
            // Cleanup
            if (File.Exists(WorkbookPath))
            {
                try { File.Delete(WorkbookPath); } catch { /* ignore cleanup errors */ }
            }
        }
    }

    /// <summary>
    /// Creates a simple workbook with 10,000 rows in column A (values 1..10000).
    /// </summary>
    private static void CreateSampleWorkbook()
    {
        const int rowCount = 10_000;
        var wb = new Workbook();
        var ws = wb.Worksheets[0];
        var cells = ws.Cells;

        for (int i = 0; i < rowCount; i++)
        {
            // Store the row index + 1 as the cell value for easy verification
            cells[i, 0].PutValue(i + 1);
        }

        wb.Save(WorkbookPath, SaveFormat.Xlsx);
        Console.WriteLine($"Sample workbook created with {rowCount} rows at '{Path.GetFullPath(WorkbookPath)}'.");
    }

    /// <summary>
    /// Safely loads a workbook from the given path.
    /// </summary>
    private static Workbook LoadWorkbookSafely(string path)
    {
        if (!File.Exists(path))
            throw new FileNotFoundException($"Workbook file not found: {path}");

        try
        {
            return new Workbook(path);
        }
        catch (Exception ex)
        {
            throw new InvalidOperationException($"Failed to load workbook '{path}': {ex.Message}", ex);
        }
    }

    /// <summary>
    /// Executes a multithreaded read scenario on the supplied workbook.
    /// Each thread reads the entire column A and records the values it observed.
    /// After all threads finish, the method checks for inconsistencies.
    /// </summary>
    /// <param name="workbook">The workbook to read from.</param>
    private static void RunConcurrentReadTest(Workbook workbook)
    {
        const int threadCount = 8;   // Number of concurrent readers
        const int rowsToRead = 10_000;
        var ws = workbook.Worksheets[0];
        var cells = ws.Cells;

        // Thread‑safe collection to store each thread's read results
        var threadResults = new ConcurrentDictionary<int, List<int>>();

        // Barrier to start all threads simultaneously (maximises contention)
        var startBarrier = new Barrier(threadCount);

        var tasks = new List<Task>();
        for (int t = 0; t < threadCount; t++)
        {
            int threadId = t; // capture loop variable
            var task = Task.Run(() =>
            {
                try
                {
                    // Wait for all threads to be ready
                    startBarrier.SignalAndWait();

                    var localValues = new List<int>(rowsToRead);
                    for (int row = 0; row < rowsToRead; row++)
                    {
                        // Read the cell value as an integer
                        int value = cells[row, 0].IntValue;
                        localValues.Add(value);
                    }

                    // Store the result for later analysis
                    threadResults[threadId] = localValues;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Thread {threadId} encountered an error: {ex.Message}");
                }
            });

            tasks.Add(task);
        }

        // Wait for all tasks to finish
        Task.WaitAll(tasks.ToArray());

        // -----------------------------------------------------------------
        // 3. Analyse the collected results for inconsistencies
        // -----------------------------------------------------------------
        bool anyInconsistency = false;
        for (int row = 0; row < rowsToRead; row++)
        {
            int expected = row + 1;
            var observedValues = new HashSet<int>();

            foreach (var kvp in threadResults)
            {
                observedValues.Add(kvp.Value[row]);
            }

            if (observedValues.Count != 1 || !observedValues.Contains(expected))
            {
                anyInconsistency = true;
                Console.WriteLine($"Row {row + 1}: Expected {expected}, observed values = [{string.Join(", ", observedValues)}]");
                break; // stop after first discrepancy for demo purposes
            }
        }

        if (!anyInconsistency)
        {
            Console.WriteLine($"No inconsistencies detected (all {threadCount} threads read identical data).");
        }
        else
        {
            Console.WriteLine("Inconsistencies detected!");
        }
    }
}