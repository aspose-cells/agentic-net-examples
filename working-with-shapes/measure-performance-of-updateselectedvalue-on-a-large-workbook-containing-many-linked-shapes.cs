using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        const string inputFile = "LargeWorkbook.xlsx";
        const string outputFile = "LargeWorkbook_Updated.xlsx";

        // Verify that the input workbook exists to avoid FileNotFoundException.
        if (!File.Exists(inputFile))
        {
            Console.WriteLine($"Error: Input file \"{inputFile}\" not found.");
            return;
        }

        try
        {
            // Load the workbook that contains many linked shapes.
            Workbook workbook = new Workbook(inputFile);

            // Get the first worksheet (or any worksheet you want to test).
            Worksheet worksheet = workbook.Worksheets[0];

            // Warm‑up call (optional) to avoid one‑time JIT overhead affecting the measurement.
            // Use Workbook.CalculateFormula to refresh linked shape values.
            workbook.CalculateFormula();

            // Measure the execution time of the refresh operation.
            Stopwatch stopwatch = new Stopwatch();
            stopwatch.Start();

            // Refresh linked shape values.
            workbook.CalculateFormula();

            stopwatch.Stop();

            // Output the elapsed time in milliseconds.
            Console.WriteLine($"Refresh execution time: {stopwatch.ElapsedMilliseconds} ms");

            // Save the workbook after the update (optional, just to demonstrate the save rule).
            workbook.Save(outputFile);
            Console.WriteLine($"Workbook saved as \"{outputFile}\".");
        }
        catch (Exception ex)
        {
            // Catch any runtime exceptions and display a friendly message.
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}