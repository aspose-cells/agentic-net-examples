using System;
using System.Threading;
using Aspose.Cells;

namespace AsposeCellsCancellationDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output file (adjust as needed)
            const string outputPath = "CalculatedWorkbook.xlsx";

            // Create a new workbook and get the first worksheet
            using (Workbook workbook = new Workbook())
            {
                Worksheet sheet = workbook.Worksheets[0];

                // Populate a large range with data to make calculation take noticeable time
                const int rowCount = 20000;
                for (int i = 0; i < rowCount; i++)
                {
                    // Fill column A with incremental numbers
                    sheet.Cells[i, 0].PutValue(i + 1);
                }

                // Add a heavy formula that sums the whole column
                sheet.Cells[0, 1].Formula = $"=SUM(A1:A{rowCount})";

                // ------------------------------------------------------------
                // Set up interruption monitoring
                // ------------------------------------------------------------
                // Create an interrupt monitor and assign it to the workbook
                InterruptMonitor interruptMonitor = new InterruptMonitor();
                workbook.InterruptMonitor = interruptMonitor;

                // Create a CancellationTokenSource that will cancel after a timeout
                TimeSpan timeout = TimeSpan.FromSeconds(3); // adjust timeout as required
                using (CancellationTokenSource cts = new CancellationTokenSource(timeout))
                {
                    // Register a callback that will be invoked when the token is cancelled.
                    // The callback simply signals the interrupt monitor.
                    cts.Token.Register(() =>
                    {
                        Console.WriteLine("Cancellation requested – interrupting calculation...");
                        interruptMonitor.Interrupt();
                    });

                    try
                    {
                        Console.WriteLine("Starting workbook calculation...");

                        // Perform the calculation. This call will block until the calculation
                        // finishes or the interrupt monitor signals an interruption.
                        workbook.CalculateFormula();

                        Console.WriteLine("Calculation completed successfully.");
                    }
                    catch (CellsException ex) when (ex.Code == ExceptionType.Interrupted)
                    {
                        Console.WriteLine("Calculation was interrupted due to timeout.");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"An unexpected error occurred: {ex.Message}");
                    }
                }

                // Save the workbook (it may contain partially calculated results)
                try
                {
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to '{outputPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save workbook: {ex.Message}");
                }
            }

            Console.WriteLine("Program finished. Press any key to exit.");
            Console.ReadKey();
        }
    }
}