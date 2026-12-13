// Title: How to cancel a long‑running Excel workbook load in C# using Aspose.Cells InterruptMonitor
// Common Searches: C# Aspose.Cells interrupt long running workbook load | Cancel loading large .xlsx file with InterruptMonitor in .NET | Example of using InterruptMonitor to stop workbook load in Aspose.Cells | Handle CellsException Interrupted when loading Excel with Aspose.Cells | Terminate slow workbook load operation using Aspose.Cells API
// Tags: Aspose.Cells InterruptMonitor cancel load | interrupt workbook loading C# | handle CellsException Interrupted code | load large .xlsx with cancellation support | .NET Excel load interruption example | monitor long-running workbook load Aspose.Cells

using System;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using Aspose.Cells;

namespace InterruptMonitorDemo
{
    // The sample creates a sizable temporary workbook, sets an InterruptMonitor in LoadOptions, and launches a background task that calls Interrupt shortly after the load starts. When the Workbook constructor is invoked, the load is aborted, a CellsException with the Interrupted code is caught, and the temporary file is cleaned up.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for a temporary large workbook
            string tempFilePath = Path.Combine(Path.GetTempPath(), "LargeWorkbook.xlsx");

            // Create a large workbook to make the load operation take noticeable time
            try
            {
                CreateLargeWorkbook(tempFilePath);
                Console.WriteLine($"Large workbook created at: {tempFilePath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create large workbook: {ex.Message}");
                return;
            }

            // Instantiate the interrupt monitor
            InterruptMonitor monitor = new InterruptMonitor();

            // Prepare load options with the monitor assigned before loading
            LoadOptions loadOptions = new LoadOptions
            {
                InterruptMonitor = monitor
            };

            // Start a background task that will request interruption shortly after load begins
            Task.Run(() =>
            {
                // Give the load operation a moment to start
                Thread.Sleep(200); // 200 ms delay (adjust as needed)
                Console.WriteLine("Interruption requested via InterruptMonitor.Interrupt().");
                // The Interrupt method signals the running operation to stop
                monitor.Interrupt();
            });

            Workbook workbook = null;
            try
            {
                Console.WriteLine("Beginning workbook load operation...");
                // Load the workbook with interrupt monitoring
                workbook = new Workbook(tempFilePath, loadOptions);
                Console.WriteLine("Workbook loaded successfully (unexpected, should have been interrupted).");
            }
            catch (CellsException ex) when (ex.Code == ExceptionType.Interrupted)
            {
                // Expected path when the operation is interrupted
                Console.WriteLine("Load operation was successfully interrupted.");
            }
            catch (Exception ex)
            {
                // Any other unexpected exception
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
            }
            finally
            {
                // Clean up the temporary file
                if (File.Exists(tempFilePath))
                {
                    try
                    {
                        File.Delete(tempFilePath);
                        Console.WriteLine("Temporary file deleted.");
                    }
                    catch (Exception cleanupEx)
                    {
                        Console.WriteLine($"Failed to delete temporary file: {cleanupEx.Message}");
                    }
                }
            }
        }

        /// <param name="filePath">Full path where the workbook will be saved.</param>
        private static void CreateLargeWorkbook(string filePath)
        {
            // Create a new workbook and get the first worksheet
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate the worksheet with data (e.g., 5,000 rows × 50 columns)
            const int rows = 5000;
            const int cols = 50;

            for (int row = 0; row < rows; row++)
            {
                for (int col = 0; col < cols; col++)
                {
                    ws.Cells[row, col].PutValue(row * col);
                }
            }

            // Save the workbook to the specified location
            wb.Save(filePath);
        }
    }
}
