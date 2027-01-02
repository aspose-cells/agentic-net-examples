using System;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using Aspose.Cells;

namespace AsposeCellsPauseResumeCalculation
{
    // Custom interrupt monitor that can be triggered programmatically
    public class TimeBasedInterruptMonitor : AbstractInterruptMonitor
    {
        private volatile bool _interrupted = false;

        // Property required by AbstractInterruptMonitor
        public override bool IsInterruptionRequested => _interrupted;

        // External method to request an interruption
        public void Interrupt()
        {
            _interrupted = true;
        }

        // Reset the flag so the same monitor can be reused for a later resume
        public void Reset()
        {
            _interrupted = false;
        }
    }

    class Program
    {
        // Threshold after which the calculation will be paused (in milliseconds)
        private const int PauseThresholdMs = 2000;

        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook with a large number of formulas to make the
                //    calculation take noticeable time.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Fill 10,000 rows with simple formulas that depend on the previous row.
                const int rows = 10000;
                cells["A1"].PutValue(1);
                for (int i = 2; i <= rows; i++)
                {
                    // Each cell sums the value above with a constant.
                    string formula = $"=A{i - 1}+1";
                    cells[$"A{i}"].Formula = formula;
                }

                // -----------------------------------------------------------------
                // 2. Set up the custom interrupt monitor.
                // -----------------------------------------------------------------
                var monitor = new TimeBasedInterruptMonitor();
                workbook.InterruptMonitor = monitor;

                // -----------------------------------------------------------------
                // 3. Start the calculation on a background task.
                // -----------------------------------------------------------------
                Task calculationTask = Task.Run(() =>
                {
                    try
                    {
                        Console.WriteLine("Calculation started...");
                        // This will calculate all formulas in the workbook.
                        workbook.CalculateFormula();
                        Console.WriteLine("Calculation completed without interruption.");
                    }
                    catch (CellsException ex) when (ex.Code == ExceptionType.Interrupted)
                    {
                        Console.WriteLine("Calculation was interrupted (paused).");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Unexpected error during calculation: {ex.Message}");
                    }
                });

                // -----------------------------------------------------------------
                // 4. Wait for the predefined time threshold and then pause the calculation.
                // -----------------------------------------------------------------
                Thread.Sleep(PauseThresholdMs);
                Console.WriteLine($"Time threshold of {PauseThresholdMs} ms reached – requesting pause.");
                monitor.Interrupt();

                // Wait for the background task to acknowledge the interruption.
                calculationTask.Wait();

                // -----------------------------------------------------------------
                // 5. At this point the workbook is in a partially‑calculated state.
                //    We can safely resume the calculation later.
                // -----------------------------------------------------------------
                Console.WriteLine("Press ENTER to resume calculation...");
                Console.ReadLine();

                // Reset the monitor so it no longer signals interruption.
                monitor.Reset();

                try
                {
                    Console.WriteLine("Resuming calculation...");
                    // Re‑run the calculation. Since the monitor no longer interrupts,
                    // the calculation will finish and all remaining formulas will be evaluated.
                    workbook.CalculateFormula();
                    Console.WriteLine("Resumed calculation completed successfully.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error while resuming calculation: {ex.Message}");
                    return;
                }

                // -----------------------------------------------------------------
                // 6. Save the workbook to verify that all data is intact.
                // -----------------------------------------------------------------
                string outputPath = "PausedAndResumedWorkbook.xlsx";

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
            catch (Exception ex)
            {
                Console.WriteLine($"Fatal error: {ex.Message}");
            }
        }
    }
}