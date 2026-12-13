// Title: Abort loading a large Excel workbook with a SystemTimeInterruptMonitor timeout in Aspose.Cells for .NET (C#)
// Common Searches: c# aspocells interruptmonitor abort workbook load after timeout | set maximum load time for Excel workbook using Aspose.Cells .NET | handle CellsException interrupted when loading large .xlsx with Aspose.Cells | use SystemTimeInterruptMonitor to limit workbook load duration in C# | aspocells loadoptions interruptmonitor configuration example | abort workbook save operation with time limit using Aspose.Cells
// Tags: SystemTimeInterruptMonitor load timeout | Aspose.Cells workbook load interrupt monitor | LoadOptions InterruptMonitor configuration | CellsException Interrupted handling | C# enforce workbook load time limit | Aspose.Cells performance timeout handling

using System;
using System.IO;
using Aspose.Cells;

namespace InterruptMonitorDemo
{
    // The sample checks that the target Excel file exists, creates a SystemTimeInterruptMonitor with a 2‑second limit, attaches it to LoadOptions, starts monitoring, and attempts to load the workbook. If loading exceeds the limit, Aspose.Cells throws a CellsException with the Interrupted code, which is caught and reported. The same monitor is then reused to enforce a 1.5‑second limit on the workbook save operation, demonstrating how to abort both load and save actions based on time constraints.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook to be loaded.
            string workbookPath = "Large.xlsx";

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: File \"{workbookPath}\" does not exist.");
                return;
            }

            // Maximum allowed loading time (milliseconds).
            const int loadTimeLimitMs = 2000; // 2 seconds

            // Create a SystemTimeInterruptMonitor.
            // false => throw an exception when interrupted.
            SystemTimeInterruptMonitor monitor = new SystemTimeInterruptMonitor(false);

            // Attach the monitor to LoadOptions.
            LoadOptions loadOptions = new LoadOptions
            {
                InterruptMonitor = monitor
            };

            // Start monitoring before the load operation.
            monitor.StartMonitor(loadTimeLimitMs);
            Console.WriteLine($"Started load monitor with a time limit of {loadTimeLimitMs} ms.");

            try
            {
                // Load the workbook with the configured monitor.
                Workbook workbook = new Workbook(workbookPath, loadOptions);
                Console.WriteLine("Workbook loaded successfully within the time limit.");

                // Re‑use the monitor for the save operation.
                monitor.StartMonitor(1500); // 1.5 seconds for save
                workbook.Save("SavedOutput.xlsx");
                Console.WriteLine("Workbook saved successfully.");
            }
            catch (Exception ex)
            {
                // Check if the operation was interrupted.
                if (ex is CellsException cellsEx && cellsEx.Code == ExceptionType.Interrupted)
                {
                    Console.WriteLine("Operation was aborted because it exceeded the time limit.");
                }
                else
                {
                    Console.WriteLine($"An unexpected error occurred: {ex.Message}");
                }
            }
            // No FinishMonitor call needed for SystemTimeInterruptMonitor.
        }
    }
}
