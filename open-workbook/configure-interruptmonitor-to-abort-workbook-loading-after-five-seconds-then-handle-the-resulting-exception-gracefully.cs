using System;
using System.IO;
using System.Threading;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        const string filePath = "large.xlsx";

        // Ensure the sample workbook exists before attempting to load it.
        if (!File.Exists(filePath))
        {
            CreateSampleWorkbook(filePath, rows: 20000, columns: 10);
        }

        // Create an InterruptMonitor that can abort long‑running operations.
        InterruptMonitor monitor = new InterruptMonitor();

        // Set up a timer that will trigger the interrupt after 5 seconds.
        using (Timer timer = new Timer(state => monitor.Interrupt(),
                                        null,
                                        dueTime: TimeSpan.FromSeconds(5),
                                        period: Timeout.InfiniteTimeSpan))
        {
            // Assign the monitor to the workbook that will be loaded.
            Workbook workbook = new Workbook
            {
                InterruptMonitor = monitor
            };

            try
            {
                Console.WriteLine($"Starting to load workbook \"{filePath}\" (will be interrupted after 5 seconds)...");

                // Load the workbook – the monitor may abort this operation.
                workbook = new Workbook(filePath);

                // Loading completed before the timeout – cancel the timer.
                timer.Change(Timeout.Infinite, Timeout.Infinite);
                Console.WriteLine("Workbook loaded successfully.");
            }
            catch (CellsException ex) when (ex.Code == ExceptionType.Interrupted)
            {
                // The loading operation was interrupted by the monitor.
                Console.WriteLine("Loading was interrupted after the 5‑second timeout.");
            }
            catch (Exception ex)
            {
                // Any other unexpected exception.
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
            }
        }

        Console.WriteLine("Program finished. Press any key to exit.");
        Console.ReadKey();
    }

    /// <summary>
    /// Creates a sample workbook with the specified size and saves it to the given path.
    /// </summary>
    private static void CreateSampleWorkbook(string path, int rows, int columns)
    {
        try
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate the worksheet with dummy data.
            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < columns; c++)
                {
                    ws.Cells[r, c].PutValue($"R{r + 1}C{c + 1}");
                }
            }

            wb.Save(path, SaveFormat.Xlsx);
            Console.WriteLine($"Sample workbook created at \"{path}\" ({rows} rows × {columns} columns).");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
            throw;
        }
    }
}