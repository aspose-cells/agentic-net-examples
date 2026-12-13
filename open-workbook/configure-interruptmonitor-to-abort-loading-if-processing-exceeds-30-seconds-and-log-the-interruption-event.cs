// Title: Configure Aspose.Cells InterruptMonitor to abort workbook loading after 30 seconds and log the interruption in C#
// Common Searches: C# Aspose.Cells set SystemTimeInterruptMonitor to stop workbook load after a 30‑second limit | How to catch CellsException with Interrupted code when loading a large Excel file using Aspose.Cells | Abort Excel file loading with a timeout using LoadOptions InterruptMonitor in .NET | Log an interruption event when workbook loading exceeds a time limit with Aspose.Cells | Configure a time‑based interrupt monitor for workbook loading in Aspose.Cells C#
// Tags: SystemTimeInterruptMonitor 30‑second timeout | LoadOptions InterruptMonitor setup C# | catch CellsException Interrupted Aspose.Cells | abort workbook loading Aspose.Cells | log interruption event Aspose.Cells | large workbook load performance Aspose.Cells | Excel loading timeout Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace InterruptMonitorDemo
{
    // The example creates a large XLSX file, configures a SystemTimeInterruptMonitor with a 30‑second limit via LoadOptions, attempts to load the workbook, catches the CellsException marked as Interrupted when the limit is exceeded, logs the interruption, and cleans up the temporary file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the temporary large workbook
            string tempFilePath = Path.Combine(Path.GetTempPath(), "LargeWorkbook.xlsx");

            // ------------------------------------------------------------
            // Step 1: Create a large workbook to ensure loading takes time.
            // ------------------------------------------------------------
            CreateLargeWorkbook(tempFilePath, rows: 5000, columns: 50);
            Console.WriteLine($"Large workbook created at: {tempFilePath}");

            // ------------------------------------------------------------
            // Step 2: Set up the interrupt monitor (30 seconds limit)
            // ------------------------------------------------------------
            // false => an exception will be thrown when interruption occurs
            SystemTimeInterruptMonitor monitor = new SystemTimeInterruptMonitor(false);
            LoadOptions loadOptions = new LoadOptions
            {
                InterruptMonitor = monitor
            };

            // Start monitoring with a 30,000 ms (30 seconds) limit
            monitor.StartMonitor(30000);
            Console.WriteLine("Interrupt monitor started with a 30‑second time limit.");

            // ------------------------------------------------------------
            // Step 3: Attempt to load the workbook with the monitor attached
            // ------------------------------------------------------------
            try
            {
                Workbook wb = new Workbook(tempFilePath, loadOptions);
                Console.WriteLine("Workbook loaded successfully within the time limit.");
                // Optionally, you can work with the workbook here.
                wb.Dispose();
            }
            catch (CellsException ex) when (ex.Code == ExceptionType.Interrupted)
            {
                // ------------------------------------------------------------
                // Step 4: Handle the interruption event
                // ------------------------------------------------------------
                Console.WriteLine("Loading was interrupted because it exceeded the 30‑second limit.");
                Console.WriteLine($"Exception Message: {ex.Message}");
            }
            catch (Exception ex)
            {
                // Any other unexpected errors
                Console.WriteLine("An unexpected error occurred during loading:");
                Console.WriteLine(ex.ToString());
            }
            finally
            {
                // Clean up the temporary file
                try
                {
                    if (File.Exists(tempFilePath))
                    {
                        File.Delete(tempFilePath);
                        Console.WriteLine("Temporary file deleted.");
                    }
                }
                catch (Exception cleanupEx)
                {
                    Console.WriteLine($"Failed to delete temporary file: {cleanupEx.Message}");
                }
            }
        }

        private static void CreateLargeWorkbook(string filePath, int rows, int columns)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < columns; c++)
                {
                    cells[r, c].PutValue($"R{r + 1}C{c + 1}");
                }
            }

            // Save the workbook to the specified path
            wb.Save(filePath, SaveFormat.Xlsx);
            wb.Dispose();
        }
    }
}
