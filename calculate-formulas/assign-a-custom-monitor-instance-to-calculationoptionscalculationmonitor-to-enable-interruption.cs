using System;
using System.IO;
using System.Threading;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Verify that the input file exists before attempting to load it.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found.");
                return;
            }

            // Load the workbook from the input file.
            Workbook workbook = new Workbook(inputPath);

            // Set up calculation options (no custom monitor needed).
            CalculationOptions calcOptions = new CalculationOptions();

            // Perform the calculation on a separate thread.
            Thread calcThread = new Thread(() =>
            {
                try
                {
                    workbook.CalculateFormula(calcOptions);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Calculation error: {ex.Message}");
                }
            });

            calcThread.Start();

            // Example: wait for a short period before proceeding.
            Thread.Sleep(2000);

            // Wait for the calculation thread to finish.
            calcThread.Join();

            // Save the workbook to the output file.
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Unexpected error: {ex.Message}");
        }
    }
}