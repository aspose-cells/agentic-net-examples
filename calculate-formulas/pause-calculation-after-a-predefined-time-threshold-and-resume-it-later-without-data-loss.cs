// Title: Pause Excel formula calculation after a time limit and resume it later using Aspose.Cells for .NET
// Common Searches: C# interrupt Aspose.Cells workbook calculation after a specific number of milliseconds | How to resume a formula calculation that was paused with InterruptMonitor in Aspose.Cells | Using CalculationOptions to continue Excel calculation after an interruption in .NET | Example of time‑based pause and resume of Excel formula evaluation with Aspose.Cells
// Tags: Aspose.Cells interrupt monitor calculation pause | resume calculation using CalculationOptions | time‑based calculation interruption .NET | handling CellsException interrupted | partial workbook calculation resume

using System;
using System.IO;
using System.Threading;
using Aspose.Cells;

namespace AsposeCellsCalculationPauseResume
{
    // The sample creates a workbook if missing, loads it, and attaches an InterruptMonitor that triggers after 2000 ms via a background thread. The first CalculateFormula call may be interrupted, which is caught as a CellsException. After user confirmation, the program resumes calculation with CalculationOptions and saves the fully evaluated workbook.
    class Program
    {
        // Time (in milliseconds) after which the calculation will be paused
        private const int PauseAfterMs = 2000;

        static void Main(string[] args)
        {
            // Paths for input and output workbooks
            string inputPath = "InputWorkbook.xlsx";
            string outputPath = "OutputWorkbook.xlsx";

            // Ensure the input workbook exists; create a simple one if missing
            if (!File.Exists(inputPath))
            {
                try
                {
                    var wb = new Workbook();
                    var ws = wb.Worksheets[0];
                    ws.Cells["A1"].PutValue(1);
                    ws.Cells["A2"].PutValue(2);
                    ws.Cells["A3"].Formula = "=SUM(A1:A2)"; // simple formula for demo
                    wb.Save(inputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"[Info] Created sample input workbook at '{inputPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[Error] Failed to create sample input workbook: {ex.Message}");
                    return;
                }
            }

            Workbook workbook;
            try
            {
                // Load the workbook
                workbook = new Workbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[Error] Unable to load workbook '{inputPath}': {ex.Message}");
                return;
            }

            Worksheet sheet = workbook.Worksheets[0];

            // Prepare a monitor that can interrupt the calculation
            var monitor = new InterruptMonitor();
            workbook.InterruptMonitor = monitor;

            // Start a background thread that will request interruption after the threshold
            Thread interruptThread = new Thread(() =>
            {
                Thread.Sleep(PauseAfterMs);
                Console.WriteLine($"[InterruptThread] Time threshold reached ({PauseAfterMs} ms). Requesting interruption...");
                monitor.Interrupt();
            })
            { IsBackground = true };
            interruptThread.Start();

            bool calculationCompleted = false;

            // First attempt: calculation may be interrupted
            try
            {
                Console.WriteLine("[Main] Starting full workbook calculation...");
                workbook.CalculateFormula();
                calculationCompleted = true; // No interruption occurred
                Console.WriteLine("[Main] Calculation finished without interruption.");
            }
            catch (CellsException ex) when (ex.Code == ExceptionType.Interrupted)
            {
                Console.WriteLine("[Main] Calculation was interrupted as expected.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[Main] Unexpected error during calculation: {ex.Message}");
                return;
            }

            // If the calculation was interrupted, allow the user to resume it
            if (!calculationCompleted)
            {
                Console.WriteLine("[Main] Press ENTER to resume calculation...");
                Console.ReadLine();

                // Remove the previous monitor (optional) and set a fresh one if needed later
                workbook.InterruptMonitor = null;

                try
                {
                    Console.WriteLine("[Main] Resuming calculation...");
                    var calcOptions = new CalculationOptions
                    {
                        Recursive = true // Ensure dependent worksheets are recalculated
                    };
                    workbook.CalculateFormula(calcOptions);
                    Console.WriteLine("[Main] Resumed calculation completed successfully.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[Main] Error during resumed calculation: {ex.Message}");
                    return;
                }
            }

            // Save the fully calculated workbook
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"[Main] Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[Main] Failed to save workbook: {ex.Message}");
            }
        }
    }
}
