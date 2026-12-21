// Title: Use a CancellationToken to cancel Workbook.CalculateFormula after a timeout in Aspose.Cells for .NET
// Common Searches: c# how to stop Aspose.Cells CalculateFormula after a few seconds | using CancellationTokenSource to interrupt long running formula calculation in Aspose.Cells | example of InterruptMonitor with timeout for workbook.CalculateFormula in .NET | cancel Excel formula evaluation in Aspose.Cells when operation exceeds time limit | Aspose.Cells calculateformula cancellation token timeout sample
// Tags: cancellation token interrupt aspose cells calculation | interruptmonitor usage aspose cells | calculateformula timeout handling .net | excel formula evaluation cancellation aspose | large workbook formula performance aspose cells

using System;
using System.Threading;
using Aspose.Cells;

namespace AsposeCellsCancellationDemo
{
    // The example creates a workbook filled with thousands of formulas, assigns an InterruptMonitor to the workbook, and uses a CancellationTokenSource with a 3‑second timeout. When the token fires, it calls interruptMonitor.Interrupt(), causing Workbook.CalculateFormula() to throw a CellsException with the Interrupted code. The exception is caught, the partial results are saved, and the process demonstrates how to abort long‑running formula calculations in Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source workbook (can be any existing file or a newly created one)
            const string sourceFile = "LargeFormulas.xlsx";

            // Create a workbook with a large number of formulas to ensure calculation takes noticeable time
            Workbook workbook = CreateLargeFormulaWorkbook();

            // Save the workbook to a file so we can see the effect of cancellation later (optional)
            workbook.Save(sourceFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook with many formulas saved to '{sourceFile}'.");

            // Prepare the interrupt monitor – this allows us to abort long‑running operations
            InterruptMonitor interruptMonitor = new InterruptMonitor();
            workbook.InterruptMonitor = interruptMonitor;

            // Define a timeout after which the calculation should be cancelled
            TimeSpan timeout = TimeSpan.FromSeconds(3);
            using (CancellationTokenSource cts = new CancellationTokenSource(timeout))
            {
                // When the token is cancelled (i.e., timeout elapsed), trigger the interrupt
                cts.Token.Register(() =>
                {
                    Console.WriteLine("Timeout reached – requesting calculation interruption...");
                    interruptMonitor.Interrupt();
                });

                try
                {
                    Console.WriteLine("Starting full workbook calculation...");
                    // Calculate all formulas in the workbook.
                    // The calculation will be aborted automatically when the interrupt monitor is triggered.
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

            // Save the (potentially partially calculated) workbook
            const string resultFile = "ResultAfterCancellation.xlsx";
            workbook.Save(resultFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{resultFile}'.");
        }

        /// <returns>A Workbook instance populated with formulas.</returns>
        private static Workbook CreateLargeFormulaWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate column A with numeric values
            for (int row = 0; row < 5000; row++)
            {
                ws.Cells[row, 0].PutValue(row + 1);
            }

            // Add a heavy formula in column B that sums a large range.
            // Repeating the same heavy formula many times forces the engine to spend time.
            for (int row = 0; row < 5000; row++)
            {
                // Example: each cell in B sums the first 4000 rows of column A
                ws.Cells[row, 1].Formula = $"=SUM(A1:A4000)";
            }

            // Optionally, add some volatile functions to increase calculation load
            for (int row = 0; row < 500; row++)
            {
                ws.Cells[row, 2].Formula = "=NOW()";
            }

            return wb;
        }
    }
}
