// Title: Abort loading a large Excel workbook after 10 seconds with Aspose.Cells InterruptMonitor in C#
// Common Searches: C# Aspose.Cells how to stop workbook loading after a time limit | set a 10 second timeout for loading an .xlsx file using InterruptMonitor | catch CellsException Interrupted when loading large Excel files in C# | use System.Threading.Timer to cancel Aspose.Cells workbook load | configure LoadOptions.InterruptMonitor to prevent long Excel load times
// Tags: Aspose.Cells InterruptMonitor workbook load timeout | C# timer based cancellation of Excel file loading | LoadOptions with InterruptMonitor for large .xlsx files | Handling CellsException Interrupted in Aspose.Cells | Prevent excessive processing time when opening Excel workbooks

using System;
using System.IO;
using System.Threading;
using Aspose.Cells;

namespace InterruptMonitorDemo
{
    // The example creates an InterruptMonitor and a System.Threading.Timer that triggers after 10 seconds, calling Interrupt on the monitor. LoadOptions.InterruptMonitor is set before constructing the Workbook, so if loading exceeds the timeout a CellsException with code Interrupted is thrown and caught; otherwise the workbook loads and basic worksheet information is displayed.
    class Program
    {
        // Duration after which the loading operation will be aborted (in milliseconds)
        private const int TimeoutMilliseconds = 10_000;

        static void Main(string[] args)
        {
            // Determine the workbook file to load
            string workbookPath = args.Length > 0 ? args[0] : "largeWorkbook.xlsx";

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                return;
            }

            // Create an InterruptMonitor instance
            InterruptMonitor monitor = new InterruptMonitor();

            // Set up a timer that will trigger the interrupt after the timeout
            Timer interruptTimer = new Timer(state =>
            {
                Console.WriteLine("Timeout reached – interrupting workbook load.");
                monitor.Interrupt();
            }, null, Timeout.Infinite, Timeout.Infinite);

            // Start the timer
            interruptTimer.Change(TimeoutMilliseconds, Timeout.Infinite);

            try
            {
                // Configure load options with the interrupt monitor
                LoadOptions loadOptions = new LoadOptions
                {
                    InterruptMonitor = monitor
                };

                Console.WriteLine($"Starting to load workbook \"{workbookPath}\"...");

                // Load the workbook using the load options (this operation respects the InterruptMonitor)
                Workbook workbook = new Workbook(workbookPath, loadOptions);

                // Loading completed before the timeout
                Console.WriteLine("Workbook loaded successfully within the allowed time.");

                // Cancel the timer as it is no longer needed
                interruptTimer.Change(Timeout.Infinite, Timeout.Infinite);

                // (Optional) Perform a simple operation to prove the workbook is usable
                Console.WriteLine($"Number of worksheets: {workbook.Worksheets.Count}");
                Console.WriteLine($"First worksheet name: {workbook.Worksheets[0].Name}");
            }
            catch (CellsException ex) when (ex.Code == ExceptionType.Interrupted)
            {
                Console.WriteLine("Loading was interrupted due to timeout (10 seconds).");
                Console.WriteLine($"Exception message: {ex.Message}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred while loading the workbook:");
                Console.WriteLine(ex.ToString());
            }
            finally
            {
                // Ensure the timer is disposed
                interruptTimer.Dispose();
            }
        }
    }
}
