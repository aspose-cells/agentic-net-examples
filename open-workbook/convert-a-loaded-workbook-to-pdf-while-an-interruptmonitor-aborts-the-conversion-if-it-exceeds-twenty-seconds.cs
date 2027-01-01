// Title: C# Convert Excel workbook to PDF with a 20‑second timeout using Aspose.Cells InterruptMonitor
// Common Searches: Aspose.Cells how to abort workbook.Save to PDF after 20 seconds in C# | C# interrupt long‑running Excel to PDF conversion with InterruptMonitor | Set a timeout for Aspose.Cells PDF export in .NET | Cancel Aspose.Cells PDF generation when it exceeds a time limit | Use System.Timers.Timer to stop Aspose.Cells PDF conversion
// Tags: Aspose.Cells PDF export timeout | InterruptMonitor usage in C# | Workbook.Save with time limit | Excel to PDF conversion abort | System.Timers.Timer interrupt Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookToPdfWithInterrupt
{
    // The example loads an Excel file into an Aspose.Cells Workbook, assigns an InterruptMonitor, and starts a 20‑second System.Timers.Timer. When the timer elapses, the monitor calls Interrupt(), causing the subsequent workbook.Save to PDF to throw a CellsException with code Interrupted. The exception is caught and reported; otherwise the PDF is saved successfully.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input workbook and output PDF
            const string inputPath = "input.xlsx";
            const string outputPath = "output.pdf";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(inputPath);

                // Create an interrupt monitor and assign it to the workbook
                InterruptMonitor monitor = new InterruptMonitor();
                workbook.InterruptMonitor = monitor;

                // Set up a timer that will trigger after 20 seconds (20000 ms)
                using (System.Timers.Timer timeoutTimer = new System.Timers.Timer(20000) { AutoReset = false })
                {
                    timeoutTimer.Elapsed += (sender, e) =>
                    {
                        Console.WriteLine("Timeout reached – interrupting the PDF conversion.");
                        monitor.Interrupt();
                    };

                    // Start the timer before beginning the conversion
                    timeoutTimer.Start();

                    try
                    {
                        Console.WriteLine("Starting PDF conversion...");
                        // Perform the conversion; this call respects the InterruptMonitor
                        workbook.Save(outputPath, SaveFormat.Pdf);
                        Console.WriteLine($"PDF successfully saved to \"{outputPath}\".");
                    }
                    catch (CellsException ex) when (ex.Code == ExceptionType.Interrupted)
                    {
                        Console.WriteLine("The conversion was aborted because it exceeded the 20‑second limit.");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"An unexpected error occurred during conversion: {ex.Message}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
            }
        }
    }
}
