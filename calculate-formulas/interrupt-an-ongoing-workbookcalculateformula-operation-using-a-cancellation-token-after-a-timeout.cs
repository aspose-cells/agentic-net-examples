using System;
using System.Threading;
using System.Threading.Tasks;
using Aspose.Cells;

namespace AsposeCellsInterruptDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to a license file (optional). Remove if not using a license.
            // License license = new License();
            // license.SetLicense("Aspose.Total.NET.lic");

            // Create a workbook with a large number of formulas to ensure the calculation takes noticeable time.
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            const int rows = 20000; // Adjust to make calculation sufficiently long.
            for (int i = 0; i < rows; i++)
            {
                // Each cell in column B will sum a range of 100 cells in column A.
                sheet.Cells[i, 0].PutValue(i + 1); // Column A values.
                sheet.Cells[i, 1].Formula = $"=SUM(A{Math.Max(1, i - 99)}:A{i + 1})";
            }

            // Set up the interrupt monitor.
            InterruptMonitor interruptMonitor = new InterruptMonitor();
            workbook.InterruptMonitor = interruptMonitor;

            // Cancellation token that will fire after a timeout.
            TimeSpan timeout = TimeSpan.FromSeconds(5);
            using (CancellationTokenSource cts = new CancellationTokenSource())
            {
                // Start a task that will perform the calculation.
                Task calculationTask = Task.Run(() =>
                {
                    try
                    {
                        Console.WriteLine("Starting workbook.CalculateFormula()...");
                        // This method calculates all formulas in the workbook.
                        workbook.CalculateFormula();
                        Console.WriteLine("Calculation completed successfully.");
                    }
                    catch (CellsException ex) when (ex.Code == ExceptionType.Interrupted)
                    {
                        Console.WriteLine("Calculation was interrupted by the monitor.");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Unexpected exception: {ex.Message}");
                    }
                }, cts.Token);

                // Start a timer that will trigger the interrupt after the timeout.
                Task delayTask = Task.Delay(timeout, cts.Token).ContinueWith(t =>
                {
                    if (!t.IsCanceled)
                    {
                        Console.WriteLine($"Timeout of {timeout.TotalSeconds} seconds reached. Interrupting calculation...");
                        interruptMonitor.Interrupt();
                    }
                }, TaskScheduler.Default);

                // Wait for the calculation task to finish.
                try
                {
                    Task.WaitAny(calculationTask, delayTask);
                }
                finally
                {
                    // Cancel any remaining tasks to clean up.
                    cts.Cancel();
                }
            }

            // Optionally, save the workbook (it may be partially calculated).
            try
            {
                workbook.Save("InterruptedResult.xlsx", SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved as 'InterruptedResult.xlsx'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}