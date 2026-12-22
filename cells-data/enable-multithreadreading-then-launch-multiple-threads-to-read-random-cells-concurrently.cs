using System;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        const string filePath = "sample.xlsx";

        // Verify that the input file exists before attempting to load it
        if (!File.Exists(filePath))
        {
            Console.WriteLine($"Error: File not found – \"{filePath}\"");
            return;
        }

        Workbook workbook = null;
        try
        {
            // Load the workbook
            workbook = new Workbook(filePath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error loading workbook: {ex.Message}");
            return;
        }

        // Ensure the workbook contains at least one worksheet
        if (workbook.Worksheets.Count == 0)
        {
            Console.WriteLine("The workbook does not contain any worksheets.");
            return;
        }

        // Get a reference to the first worksheet
        Worksheet sheet = workbook.Worksheets[0];

        // Thread‑local Random instance (Random is not thread‑safe)
        ThreadLocal<Random> threadRandom = new ThreadLocal<Random>(() => new Random());

        int threadCount = 8;          // Number of concurrent threads
        int readsPerThread = 25;      // How many cells each thread will read

        Task[] tasks = new Task[threadCount];

        for (int i = 0; i < threadCount; i++)
        {
            tasks[i] = Task.Run(() =>
            {
                Random rnd = threadRandom.Value;

                for (int j = 0; j < readsPerThread; j++)
                {
                    try
                    {
                        // Determine the used range of the sheet
                        int maxRow = sheet.Cells.MaxDataRow;
                        int maxCol = sheet.Cells.MaxDataColumn;

                        // Guard against empty sheets
                        if (maxRow < 0 || maxCol < 0)
                            continue;

                        // Pick a random cell within the used range
                        int row = rnd.Next(0, maxRow + 1);
                        int col = rnd.Next(0, maxCol + 1);

                        // Read the cell value (read‑only operation)
                        object value = sheet.Cells[row, col].Value;

                        // Output the result (optional)
                        Console.WriteLine($"Thread {Thread.CurrentThread.ManagedThreadId}: Cell[{row},{col}] = {value}");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Thread {Thread.CurrentThread.ManagedThreadId} encountered an error: {ex.Message}");
                    }
                }
            });
        }

        // Wait for all threads to finish
        try
        {
            Task.WaitAll(tasks);
        }
        catch (AggregateException aggEx)
        {
            foreach (var ex in aggEx.InnerExceptions)
            {
                Console.WriteLine($"Task error: {ex.Message}");
            }
        }
    }
}