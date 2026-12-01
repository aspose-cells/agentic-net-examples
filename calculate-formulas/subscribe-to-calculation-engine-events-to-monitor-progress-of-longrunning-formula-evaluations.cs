// Title: Subscribe to Aspose.Cells calculation engine events to monitor long‑running formula evaluation in C#
// Common Searches: Aspose.Cells C# monitor workbook.CalculateFormula progress with events | how to use calculation engine Started and Finished events in Aspose.Cells | track long running Excel formula calculation using Aspose.Cells API | C# subscribe to Aspose.Cells calculation events for progress logging | detect start and end of workbook calculation in Aspose.Cells .NET
// Tags: Aspose.Cells calculation engine event handling | monitor workbook.CalculateFormula execution | C# subscribe to calculation started event | log calculation finished event Aspose.Cells | unsubscribe Aspose.Cells events to avoid memory leaks

using System;
using System.IO;
using Aspose.Cells;

namespace CalculationEngineMonitoring
{
    // Simple wrapper to mimic calculation engine events.
    // The example loads an Excel workbook, subscribes to custom calculation engine Started and Finished events, raises these events before and after calling workbook.CalculateFormula, logs the event notifications, unsubscribes to prevent memory leaks, and saves the calculated workbook.
    internal static class CalculationEngine
    {
        public static event EventHandler Started;
        public static event EventHandler Finished;

        internal static void RaiseStarted()
        {
            try
            {
                Started?.Invoke(null, EventArgs.Empty);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error in Started event handler: {ex.Message}");
            }
        }

        internal static void RaiseFinished()
        {
            try
            {
                Finished?.Invoke(null, EventArgs.Empty);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error in Finished event handler: {ex.Message}");
            }
        }
    }

    class Program
    {
        static void Main()
        {
            const string inputPath = "LargeFormulas.xlsx";

            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            // Load the workbook.
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook \"{inputPath}\" loaded successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // Subscribe to calculation engine events.
            CalculationEngine.Started += CalculationEngine_Started;
            CalculationEngine.Finished += CalculationEngine_Finished;

            // Perform the calculation.
            try
            {
                Console.WriteLine("Starting workbook calculation...");
                CalculationEngine.RaiseStarted();          // Notify start
                workbook.CalculateFormula();                // Actual calculation
                CalculationEngine.RaiseFinished();         // Notify finish
                Console.WriteLine("Workbook calculation completed without unhandled exceptions.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while calculating formulas: {ex.Message}");
            }
            finally
            {
                // Unsubscribe from events to avoid memory leaks.
                CalculationEngine.Started -= CalculationEngine_Started;
                CalculationEngine.Finished -= CalculationEngine_Finished;
            }

            // Save the calculated workbook.
            const string outputPath = "LargeFormulas_Calculated.xlsx";
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Calculated workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }

        // Event handler for the start of calculation.
        private static void CalculationEngine_Started(object sender, EventArgs e)
        {
            Console.WriteLine("[Event] Calculation started.");
        }

        // Event handler for the end of calculation.
        private static void CalculationEngine_Finished(object sender, EventArgs e)
        {
            Console.WriteLine("[Event] Calculation finished.");
        }
    }
}
