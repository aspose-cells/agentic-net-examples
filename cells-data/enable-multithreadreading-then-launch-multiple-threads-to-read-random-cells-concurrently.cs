using System;
using System.Collections.Generic;
using System.IO;
using System.Threading.Tasks;
using Aspose.Cells;

namespace MultiThreadReadingDemo
{
    class Program
    {
        // Number of concurrent threads/tasks
        private const int ThreadCount = 8;

        // Number of random cell reads each thread will perform
        private const int ReadsPerThread = 100;

        static void Main(string[] args)
        {
            // Path to the workbook to be loaded. Adjust as needed.
            string workbookPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "sample.xlsx");

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                return;
            }

            // Load the workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(workbookPath);
                Console.WriteLine("Workbook loaded successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // Use the first worksheet for the demo
            Worksheet worksheet = workbook.Worksheets[0];

            // Determine the data range to pick random cells from
            int maxRow = worksheet.Cells.MaxDataRow;        // zero‑based index
            int maxColumn = worksheet.Cells.MaxDataColumn;  // zero‑based index

            // If the sheet is empty, define a default range
            if (maxRow < 0) maxRow = 99;
            if (maxColumn < 0) maxColumn = 25;

            // Prepare tasks
            List<Task> tasks = new List<Task>();

            for (int i = 0; i < ThreadCount; i++)
            {
                int threadId = i; // capture loop variable
                tasks.Add(Task.Run(() => ReadRandomCells(threadId, worksheet, maxRow, maxColumn)));
            }

            // Wait for all tasks to finish
            try
            {
                Task.WaitAll(tasks.ToArray());
            }
            catch (AggregateException aggEx)
            {
                foreach (var ex in aggEx.InnerExceptions)
                {
                    Console.WriteLine($"Task error: {ex.Message}");
                }
            }

            Console.WriteLine("All threads have completed reading.");
        }

        private static void ReadRandomCells(int threadId, Worksheet worksheet, int maxRow, int maxColumn)
        {
            // Each thread gets its own Random instance to avoid contention
            Random rnd = new Random(Guid.NewGuid().GetHashCode());

            for (int i = 0; i < ReadsPerThread; i++)
            {
                int row = rnd.Next(0, maxRow + 1);
                int col = rnd.Next(0, maxColumn + 1);

                try
                {
                    // Access the cell (thread‑safe for read‑only operations)
                    Cell cell = worksheet.Cells[row, col];

                    // Retrieve the value as string (handles nulls gracefully)
                    string value = cell?.StringValue ?? "null";

                    // Synchronize console output to keep lines readable
                    lock (Console.Out)
                    {
                        Console.WriteLine($"Thread {threadId,2}: Cell [{row + 1},{col + 1}] = {value}");
                    }
                }
                catch (Exception ex)
                {
                    lock (Console.Out)
                    {
                        Console.WriteLine($"Thread {threadId,2}: Error reading cell [{row + 1},{col + 1}] - {ex.Message}");
                    }
                }
            }
        }
    }
}