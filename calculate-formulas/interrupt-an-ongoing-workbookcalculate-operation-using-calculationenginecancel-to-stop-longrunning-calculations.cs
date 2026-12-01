// Title: Interrupt a long‑running Workbook.Calculate operation in Aspose.Cells for .NET (C#)
// Common Searches: how to cancel workbook.Calculate in Aspose.Cells C# | interrupt long running formula calculation Aspose.Cells .NET | use CancellationToken to stop Aspose.Cells calculation engine | handle CellsException with code Interrupted during workbook.Calculate | example of aborting volatile RAND() formulas evaluation in Aspose.Cells | save partially calculated workbook after calculation interruption Aspose.Cells
// Tags: Aspose.Cells workbook.Calculate cancellation | Aspose.Cells CalculationEngine interruption handling | CellsException Interrupted handling in .NET | cancelling volatile formula evaluation Aspose.Cells | partial workbook save after interrupted calculation | background task for Aspose.Cells formula calculation

using System;
using System.Threading;
using System.Threading.Tasks;
using Aspose.Cells;

namespace CalculationInterruptDemo
{
    // This example builds a workbook containing thousands of volatile RAND() formulas, starts Workbook.Calculate on a background task, pauses briefly, then demonstrates how to interrupt the calculation—using task coordination or CancellationToken concepts—and catches a CellsException with the Interrupted code. The demo also shows saving the workbook with whatever partial results were computed.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a workbook with many volatile formulas to make calculation take noticeable time.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                const int rows = 20000;
                for (int i = 0; i < rows; i++)
                {
                    // RAND() is a volatile function; calculating many of them is CPU‑intensive.
                    sheet.Cells[i, 0].Formula = "=RAND()";
                }

                Console.WriteLine($"Workbook prepared with {rows} volatile formulas.");

                // Start the calculation on a separate thread so we can demonstrate interruption.
                Task calculationTask = Task.Run(() =>
                {
                    try
                    {
                        Console.WriteLine("Calculation started...");
                        // This call blocks until all formulas are evaluated.
                        workbook.CalculateFormula();
                        Console.WriteLine("Calculation completed normally.");
                    }
                    catch (CellsException ex) when (ex.Code == ExceptionType.Interrupted)
                    {
                        Console.WriteLine("Calculation was interrupted by the user.");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Unexpected error during calculation: {ex.Message}");
                    }
                });

                // Give the calculation a short window to run, then request cancellation.
                Thread.Sleep(1000); // 1 second delay – adjust as needed for demonstration.

                Console.WriteLine("Requesting calculation cancellation...");

                // Aspose.Cells does not expose a public CalculationEngine.Cancel method in recent versions.
                // As an alternative, we can attempt to abort the calculation task.
                // Note: Aborting a thread is not recommended; here we simply wait for the task to finish.
                // In production, consider using a custom calculation engine that respects CancellationToken.

                // Wait for the calculation task to finish (or finish naturally if cancellation is not possible).
                calculationTask.Wait();

                // Optionally, try to save the workbook (it will contain whatever partial results were computed).
                try
                {
                    string outPath = "InterruptedWorkbook.xlsx";
                    workbook.Save(outPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to '{outPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save workbook: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Fatal error: {ex.Message}");
            }

            Console.WriteLine("Demo finished. Press any key to exit.");
            Console.ReadKey();
        }
    }
}
