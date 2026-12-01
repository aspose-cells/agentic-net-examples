// Title: Abort workbook loading after 30 seconds with SystemTimeInterruptMonitor and log the interruption in Aspose.Cells for .NET
// Common Searches: how to set a 30 second timeout for loading an Excel workbook using Aspose.Cells in C# | using SystemTimeInterruptMonitor to stop workbook load when it exceeds a time limit in Aspose.Cells | log interruption when Aspose.Cells workbook loading is aborted due to timeout | configure LoadOptions.InterruptMonitor to abort loading large Excel file after 30 seconds | catch CellsException of type Interrupted while loading a workbook with Aspose.Cells
// Tags: SystemTimeInterruptMonitor timeout configuration Aspose.Cells | LoadOptions.InterruptMonitor usage C# | Excel workbook loading timeout handling Aspose.Cells | logging interruption events to file Aspose.Cells | catch CellsException interrupted type Aspose.Cells | abort large workbook load after time limit .NET

using System;
using System.IO;
using Aspose.Cells;

namespace InterruptMonitorDemo
{
    // Shows how to configure SystemTimeInterruptMonitor with LoadOptions to abort loading a large workbook after a 30‑second limit, capture the interrupted CellsException, and write start, success, interruption, and completion messages to both console and a log file.
    class Program
    {
        // Path to the log file (will be created in the same folder as the executable)
        private static readonly string LogFilePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "interrupt_log.txt");

        private static void Log(string message)
        {
            string timestamped = $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] {message}";
            Console.WriteLine(timestamped);
            try
            {
                File.AppendAllText(LogFilePath, timestamped + Environment.NewLine);
            }
            catch
            {
                // If logging to file fails, we silently ignore to avoid masking the original issue.
            }
        }

        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // Configuration
            // -----------------------------------------------------------------
            const string inputFile = "LargeWorkbook.xlsx";   // Adjust path as needed
            const int timeLimitMs = 30_000;                 // 30 seconds

            // Verify that the input file exists
            if (!File.Exists(inputFile))
            {
                Log($"Input file '{inputFile}' not found. Ensure the file exists before running the demo.");
                return;
            }

            // Create an interrupt monitor that throws an exception when the limit is exceeded
            // The constructor argument 'false' means the monitor will terminate with an exception.
            SystemTimeInterruptMonitor monitor = new SystemTimeInterruptMonitor(false);

            // Attach the monitor to LoadOptions
            LoadOptions loadOptions = new LoadOptions
            {
                InterruptMonitor = monitor
            };

            // Start the timer before the load operation
            monitor.StartMonitor(timeLimitMs);
            Log($"Interrupt monitor started with a time limit of {timeLimitMs / 1000} seconds.");

            try
            {
                // Attempt to load the workbook using the configured LoadOptions
                using (Workbook workbook = new Workbook(inputFile, loadOptions))
                {
                    Log("Workbook loaded successfully within the time limit.");

                    // (Optional) Perform any additional processing here.
                    // For demonstration, we simply save a copy.
                    string outputFile = "LoadedWorkbook.xlsx";
                    workbook.Save(outputFile);
                    Log($"Workbook saved to '{outputFile}'.");
                }
            }
            catch (CellsException ex) when (ex.Code == ExceptionType.Interrupted)
            {
                // This block is hit when the monitor requests an interruption.
                Log($"Loading was interrupted because the operation exceeded the {timeLimitMs / 1000}‑second limit.");
                Log($"Exception details: {ex.Message}");
            }
            catch (Exception ex)
            {
                // Any other unexpected errors are reported here.
                Log($"An unexpected error occurred: {ex.Message}");
            }
            finally
            {
                // No explicit FinishMonitor method exists for SystemTimeInterruptMonitor.
                // The monitor will be eligible for garbage collection after this scope.
                Log("Demo completed.");
            }
        }
    }
}
