using System;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using Aspose.Cells;

namespace FormulaCalculationCancellationDemo
{
    class Program
    {
        /// <summary>
        /// Entry point of the demo.
        /// The program loads an Excel workbook, starts formula calculation on a background task,
        /// and allows the user to abort the calculation by pressing the 'c' key.
        /// </summary>
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: FormulaCalculationCancellationDemo <excel-file-path>");
                return;
            }

            string filePath = args[0];
            if (!File.Exists(filePath))
            {
                Console.WriteLine($"Error: File \"{filePath}\" does not exist.");
                return;
            }

            // Load the workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(filePath);
                Console.WriteLine($"Workbook \"{Path.GetFileName(filePath)}\" loaded successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // Set calculation mode to Automatic (default) – we will run the calculation manually.
            workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Automatic;

            // Create a cancellation token source that will be triggered by user input.
            using (CancellationTokenSource cts = new CancellationTokenSource())
            {
                // Start a background task that performs the calculation.
                Task calculationTask = Task.Run(() =>
                {
                    try
                    {
                        // Calculate each worksheet separately so we can check for cancellation between them.
                        foreach (Worksheet sheet in workbook.Worksheets)
                        {
                            if (cts.Token.IsCancellationRequested)
                            {
                                Console.WriteLine($"Cancellation requested before processing worksheet \"{sheet.Name}\".");
                                return;
                            }

                            // Calculate formulas for the current worksheet.
                            // Worksheet.CalculateFormula requires CalculationOptions and a recursive flag.
                            sheet.CalculateFormula(new CalculationOptions(), false);

                            if (cts.Token.IsCancellationRequested)
                            {
                                Console.WriteLine($"Cancellation requested after processing worksheet \"{sheet.Name}\".");
                                return;
                            }
                        }

                        Console.WriteLine("Formula calculation completed successfully.");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error during calculation: {ex.Message}");
                    }
                }, cts.Token);

                // Listen for user input to cancel the operation.
                Console.WriteLine("Press 'c' to cancel formula calculation, or any other key to wait for completion.");
                ConsoleKeyInfo keyInfo = Console.ReadKey(intercept: true);
                if (keyInfo.KeyChar == 'c' || keyInfo.KeyChar == 'C')
                {
                    Console.WriteLine("\nCancellation requested by user.");
                    cts.Cancel();
                }

                // Wait for the calculation task to finish (either normally or via cancellation).
                try
                {
                    calculationTask.Wait();
                }
                catch (AggregateException ae)
                {
                    // Swallow cancellation exceptions; report any other unexpected errors.
                    foreach (var inner in ae.InnerExceptions)
                    {
                        if (inner is OperationCanceledException)
                            continue;
                        Console.WriteLine($"Unexpected error: {inner.Message}");
                    }
                }

                // If the calculation was not cancelled, optionally save the workbook.
                if (!cts.IsCancellationRequested)
                {
                    string outputPath = Path.Combine(
                        Path.GetDirectoryName(filePath) ?? Environment.CurrentDirectory,
                        Path.GetFileNameWithoutExtension(filePath) + "_Calculated.xlsx");

                    try
                    {
                        workbook.Save(outputPath, SaveFormat.Xlsx);
                        Console.WriteLine($"Calculated workbook saved to \"{outputPath}\".");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to save workbook: {ex.Message}");
                    }
                }
                else
                {
                    Console.WriteLine("Calculation was aborted; workbook was not saved.");
                }
            }
        }
    }
}