// Title: Export an Excel workbook to HTML with a 5‑second timeout using Aspose.Cells InterruptMonitor in C#
// Common Searches: c# export excel to html with Aspose.Cells and cancel after 5 seconds | using Aspose.Cells InterruptMonitor to stop a long‑running HTML export | set a timeout for workbook.Save to HTML in Aspose.Cells .NET | handle CellsException Interrupted during HTML conversion with Aspose.Cells | example of background thread interrupting Aspose.Cells export operation
// Tags: Aspose.Cells HTML export timeout handling | InterruptMonitor implementation in C# | c# workbook.Save interruption pattern | time‑limited Excel to HTML conversion | asynchronous cancellation of Aspose.Cells export

using System;
using System.IO;
using System.Threading;
using Aspose.Cells;

namespace AsposeCellsInterruptHtmlExport
{
    // The sample loads an Excel file into a Workbook, assigns an InterruptMonitor, and launches a background thread that waits 5 seconds before calling monitor.Interrupt. The workbook is then saved as HTML; if the export exceeds the timeout, a CellsException with the Interrupted code is caught, allowing graceful handling of the cancelled conversion.
    class Program
    {
        // Timeout in milliseconds after which the export will be interrupted.
        private const int ExportTimeoutMs = 5000; // 5 seconds

        static void Main(string[] args)
        {
            // Input and output file paths.
            string inputPath = "input.xlsx";
            string outputPath = "output.html";

            // Validate input file.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            // Create the workbook inside a using block to ensure proper disposal.
            using (Workbook workbook = new Workbook(inputPath))
            {
                // Create an InterruptMonitor and assign it to the workbook.
                InterruptMonitor monitor = new InterruptMonitor();
                workbook.InterruptMonitor = monitor;

                // Start a background thread that will interrupt the operation after the timeout.
                Thread interruptThread = new Thread(() =>
                {
                    // Wait for the defined timeout.
                    Thread.Sleep(ExportTimeoutMs);
                    // Request interruption.
                    Console.WriteLine("Timeout reached – requesting interruption of the export operation.");
                    monitor.Interrupt();
                });

                // Ensure the thread runs as a background thread so it does not block process exit.
                interruptThread.IsBackground = true;
                interruptThread.Start();

                try
                {
                    Console.WriteLine("Starting HTML export...");

                    // Perform the export. This call may be interrupted by the monitor.
                    workbook.Save(outputPath, SaveFormat.Html);

                    Console.WriteLine($"Export completed successfully. HTML file saved to \"{outputPath}\".");
                }
                catch (CellsException ex) when (ex.Code == ExceptionType.Interrupted)
                {
                    Console.WriteLine("Export was interrupted due to timeout.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"An unexpected error occurred: {ex.Message}");
                }
                finally
                {
                    // Clean up the monitor reference.
                    workbook.InterruptMonitor = null;
                }
            }
        }
    }
}
