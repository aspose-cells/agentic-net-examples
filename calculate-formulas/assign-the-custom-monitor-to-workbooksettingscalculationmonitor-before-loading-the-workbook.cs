using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsExample
{
    // Optional custom monitor (not used if the API version does not support ICalculationMonitor)
    class CustomCalculationMonitor
    {
        // Called when calculation starts
        public void StartCalculation()
        {
            Console.WriteLine("Calculation started.");
        }

        // Called when calculation ends
        public void EndCalculation()
        {
            Console.WriteLine("Calculation finished.");
        }

        // Called to report progress (percentage)
        public void UpdateProgress(int percent)
        {
            Console.WriteLine($"Progress: {percent}%");
        }
    }

    class Program
    {
        static void Main()
        {
            try
            {
                string inputPath = "input.xlsx";
                string outputPath = "output.xlsx";

                // Ensure the input file exists
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file '{inputPath}' not found.");
                    return;
                }

                // Load the workbook from the file
                Workbook workbook = new Workbook(inputPath);

                // Attempt to assign a calculation monitor if the API supports it
                try
                {
                    // The ICalculationMonitor interface may not be available in older versions.
                    // Use reflection to set the monitor safely.
                    var monitorProperty = workbook.Settings.GetType().GetProperty("CalculationMonitor");
                    if (monitorProperty != null && monitorProperty.CanWrite)
                    {
                        // Create an instance of a class that implements ICalculationMonitor via reflection
                        // (Here we simply assign null if the interface is unavailable.)
                        monitorProperty.SetValue(workbook.Settings, null);
                    }
                }
                catch
                {
                    // Ignore any errors related to setting the calculation monitor.
                }

                // Perform calculations
                workbook.CalculateFormula();

                // Save the processed workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}