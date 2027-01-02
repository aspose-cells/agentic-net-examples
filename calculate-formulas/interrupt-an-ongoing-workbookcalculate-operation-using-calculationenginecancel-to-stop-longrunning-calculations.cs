using System;
using System.IO;
using System.Threading;
using Aspose.Cells;

namespace AsposeCellsCalculationCancelDemo
{
    class Program
    {
        // Flag to indicate whether the calculation was cancelled
        private static bool _calculationCancelled = false;

        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook
                Workbook workbook = new Workbook();

                // Populate the first worksheet with a large number of volatile formulas
                // to make the calculation take noticeable time.
                Worksheet sheet = workbook.Worksheets[0];
                const int rows = 20000; // Adjust as needed for longer calculation
                for (int i = 0; i < rows; i++)
                {
                    // Using the volatile RAND() function forces recalculation each time.
                    sheet.Cells[i, 0].Formula = "=RAND()";
                }

                Console.WriteLine($"Workbook prepared with {rows} volatile formulas.");
                Console.WriteLine("Starting calculation on a background thread...");

                // Start the calculation on a separate thread so we can cancel it from the main thread.
                Thread calcThread = new Thread(() =>
                {
                    try
                    {
                        // This call blocks until all formulas are calculated.
                        workbook.CalculateFormula();
                        Console.WriteLine("Calculation completed successfully.");
                    }
                    catch (ThreadAbortException)
                    {
                        // The calculation thread was aborted.
                        _calculationCancelled = true;
                        Console.WriteLine("Calculation was aborted (caught ThreadAbortException).");
                        // Reset abort request to allow graceful exit.
                        Thread.ResetAbort();
                    }
                    catch (Exception ex)
                    {
                        // Any other unexpected exception
                        Console.WriteLine("An unexpected error occurred during calculation: " + ex.Message);
                    }
                });

                calcThread.Start();

                // Give the calculation a short window to run, then request cancellation.
                // In a real scenario you might base this on user input or another condition.
                Thread.Sleep(200); // Wait 200 ms (adjust as needed)

                Console.WriteLine("Requesting cancellation of the calculation...");

                // Abort the calculation thread. Note: Thread.Abort is obsolete but used here
                // to demonstrate cancellation when Aspose.Cells does not expose a direct API.
                calcThread.Abort();

                // Wait for the calculation thread to finish.
                calcThread.Join();

                if (_calculationCancelled)
                {
                    Console.WriteLine("The calculation was successfully cancelled.");
                }
                else
                {
                    Console.WriteLine("The calculation finished before cancellation could take effect.");
                }

                // Optionally, you can still save the workbook (it will contain whatever partial results were computed).
                try
                {
                    string outPath = "CancelledCalculationResult.xlsx";

                    // Ensure the directory exists before saving.
                    string outDir = Path.GetDirectoryName(outPath);
                    if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
                    {
                        Directory.CreateDirectory(outDir);
                    }

                    workbook.Save(outPath, SaveFormat.Xlsx);
                    Console.WriteLine("Workbook saved to: " + outPath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Failed to save workbook: " + ex.Message);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred in the demo: " + ex.Message);
            }

            Console.WriteLine("Demo completed. Press any key to exit.");
            Console.ReadKey();
        }
    }
}