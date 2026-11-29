// Title: Log per‑worksheet formula calculation time to a text file using Aspose.Cells for .NET
// Common Searches: how to measure formula calculation time for each worksheet with Aspose.Cells in C# | Aspose.Cells C# log worksheet formula evaluation duration to a file | record Excel sheet formula performance using Aspose.Cells Stopwatch | export formula calculation timings per sheet from a workbook using Aspose.Cells | C# Aspose.Cells calculate formulas and capture execution time per worksheet | generate CSV log of worksheet formula evaluation times with Aspose.Cells
// Tags: worksheet formula calculation timing Aspose.Cells | Aspose.Cells log formula evaluation performance | C# measure Excel formula calculation time | Aspose.Cells CalculationOptions recursive timing | export formula evaluation metrics to text file

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;

namespace FormulaEvaluationLogger
{
    // The example loads an XLSX workbook, iterates through each worksheet, creates a CalculationOptions object with Recursive enabled, uses a Stopwatch to time worksheet.CalculateFormula, records the worksheet name and elapsed milliseconds, and writes the results as CSV lines to 'FormulaEvaluationLog.txt' while also printing the timings to the console.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the input workbook path.
            // If a path is supplied as a command‑line argument it will be used,
            // otherwise a default file name "input.xlsx" in the executable folder is assumed.
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Prepare a list to hold log entries.
                List<string> logLines = new List<string>
                {
                    "Worksheet,FormulaEvaluationTime(ms)"
                };

                // Iterate through each worksheet and measure formula calculation time.
                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    // Use a fresh CalculationOptions instance for each worksheet.
                    CalculationOptions calcOptions = new CalculationOptions
                    {
                        // You can adjust options here if needed (e.g., Recursive = true).
                        Recursive = true
                    };

                    Stopwatch sw = Stopwatch.StartNew();

                    // Calculate all formulas in the current worksheet.
                    // The second parameter (true) forces dependent worksheets to be calculated as well.
                    worksheet.CalculateFormula(calcOptions, true);

                    sw.Stop();

                    // Record the elapsed time in milliseconds with high precision.
                    double elapsedMs = sw.Elapsed.TotalMilliseconds;
                    logLines.Add($"{worksheet.Name},{elapsedMs:F3}");

                    Console.WriteLine($"Worksheet \"{worksheet.Name}\" evaluated in {elapsedMs:F3} ms.");
                }

                // Determine the output log file path.
                string logPath = "FormulaEvaluationLog.txt";

                // Write the log to a text file.
                File.WriteAllLines(logPath, logLines);
                Console.WriteLine($"Formula evaluation log written to \"{Path.GetFullPath(logPath)}\".");

                // Optionally, save the workbook after calculation (if you want the calculated values persisted).
                // workbook.Save("CalculatedOutput.xlsx", SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
