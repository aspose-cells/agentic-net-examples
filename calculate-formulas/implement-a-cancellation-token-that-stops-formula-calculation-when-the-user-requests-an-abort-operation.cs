using System;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        // Verify that the input file exists to avoid FileNotFoundException
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file \"{inputPath}\" not found.");
            return;
        }

        Workbook workbook;
        try
        {
            // Load the workbook
            workbook = new Workbook(inputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load workbook: {ex.Message}");
            return;
        }

        // Create a CancellationTokenSource for user‑initiated cancellation
        CancellationTokenSource cts = new CancellationTokenSource();

        // Run formula calculation on a separate task
        Task calcTask = Task.Run(() =>
        {
            // Aspose.Cells does not support cancellation token directly,
            // so we simply perform the calculation here.
            workbook.CalculateFormula();
        }, cts.Token);

        Console.WriteLine("Formula calculation started. Press 'C' to cancel...");

        // Monitor user input for cancellation request
        while (!calcTask.IsCompleted)
        {
            if (Console.KeyAvailable && Console.ReadKey(true).Key == ConsoleKey.C)
            {
                // Signal cancellation (will not abort the calculation but will be noted)
                cts.Cancel();
                Console.WriteLine("Cancellation requested. Waiting for calculation to finish...");
                break;
            }
            Thread.Sleep(100); // Reduce CPU usage while waiting
        }

        try
        {
            // Wait for the calculation task to finish
            calcTask.Wait();

            if (cts.IsCancellationRequested)
                Console.WriteLine("Calculation completed, but cancellation was requested by the user.");
            else
                Console.WriteLine("Calculation completed successfully.");
        }
        catch (AggregateException ae)
        {
            // Handle any unexpected exceptions from the calculation task
            foreach (var inner in ae.InnerExceptions)
            {
                Console.WriteLine($"Error during calculation: {inner.Message}");
            }
            return;
        }

        // Save the workbook
        try
        {
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}