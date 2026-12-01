// Title: Assign a custom AbstractInterruptMonitor to Workbook.Settings.CalculationMonitor before loading an Excel workbook with Aspose.Cells in C#
// Common Searches: how to use a custom AbstractInterruptMonitor with Aspose.Cells when loading an Excel file in C# | set a calculation interrupt monitor in LoadOptions before opening a workbook using Aspose.Cells .NET | example of assigning a custom interrupt monitor to Workbook.Settings.CalculationMonitor in C# | prevent long-running formula calculations by attaching a custom monitor in Aspose.Cells | Aspose.Cells C# load workbook with custom interrupt monitor for formula evaluation
// Tags: custom AbstractInterruptMonitor with LoadOptions | assign calculation monitor before workbook load Aspose.Cells | interrupt monitor for formula recalculation C# | load Excel workbook using custom interrupt monitor Aspose.Cells | prevent formula calculation interruption Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCustomMonitorDemo
{
    // A simple custom monitor that inherits from AbstractInterruptMonitor.
    // For demonstration it never requests interruption.
    // The example shows how to create a SimpleInterruptMonitor derived from AbstractInterruptMonitor, attach it to LoadOptions.InterruptMonitor, and then load an Excel workbook with Aspose.Cells. The monitor is consulted during formula calculation, allowing custom interruption handling before the workbook is processed and saved.
    public class SimpleInterruptMonitor : AbstractInterruptMonitor
    {
        // Determines whether the operation should be interrupted.
        // Return true to interrupt, false to continue.
        public override bool IsInterruptionRequested => false;

        // Indicates whether an interruption should be thrown as an exception.
        // Set via constructor.
        private readonly bool _terminateWithoutException;
        public override bool TerminateWithoutException => _terminateWithoutException;

        public SimpleInterruptMonitor(bool terminateWithoutException = false)
        {
            _terminateWithoutException = terminateWithoutException;
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "SampleInput.xlsx";
            const string outputPath = "ProcessedOutput.xlsx";

            // Verify that the input file exists to avoid FileNotFoundException.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: '{inputPath}'.");
                return;
            }

            // Create an instance of the custom monitor.
            SimpleInterruptMonitor monitor = new SimpleInterruptMonitor(terminateWithoutException: false);

            // Set up load options with the interrupt monitor.
            LoadOptions loadOptions = new LoadOptions
            {
                InterruptMonitor = monitor
            };

            try
            {
                // Load the workbook using the load options that contain the monitor.
                using (Workbook workbook = new Workbook(inputPath, loadOptions))
                {
                    // Recalculate all formulas (the monitor will be consulted during calculation if needed).
                    workbook.CalculateFormula();

                    // Save the processed workbook.
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                }

                Console.WriteLine($"Workbook loaded, calculated, and saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Handle interruptions or any other errors.
                Console.WriteLine($"Operation was interrupted or failed: {ex.Message}");
            }
        }
    }
}
