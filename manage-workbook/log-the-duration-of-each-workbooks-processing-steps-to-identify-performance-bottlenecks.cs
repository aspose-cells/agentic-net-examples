using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;

namespace WorkbookPerformanceLogger
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: WorkbookPerformanceLogger <inputFolder> <outputFolder>");
                return;
            }

            string inputFolder = args[0];
            string outputFolder = args[1];

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Input folder does not exist: {inputFolder}");
                return;
            }

            if (!Directory.Exists(outputFolder))
            {
                try
                {
                    Directory.CreateDirectory(outputFolder);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create output folder: {outputFolder}. Error: {ex.Message}");
                    return;
                }
            }

            // Prepare a CSV report file
            string reportPath = Path.Combine(outputFolder, "PerformanceReport.csv");
            using (var reportWriter = new StreamWriter(reportPath, false))
            {
                reportWriter.WriteLine("Workbook,Step,DurationMs");

                // Process each .xlsx file in the input folder
                string[] workbookFiles = Directory.GetFiles(inputFolder, "*.xlsx", SearchOption.TopDirectoryOnly);
                foreach (var workbookPath in workbookFiles)
                {
                    // Ensure the file still exists before processing
                    if (!File.Exists(workbookPath))
                    {
                        Console.WriteLine($"File not found (skipped): {workbookPath}");
                        continue;
                    }

                    string workbookName = Path.GetFileName(workbookPath);
                    Console.WriteLine($"Processing workbook: {workbookName}");

                    try
                    {
                        // 1. Load workbook
                        var loadStopwatch = Stopwatch.StartNew();
                        LoadOptions loadOptions = new LoadOptions();
                        Workbook workbook = new Workbook(workbookPath, loadOptions);
                        loadStopwatch.Stop();
                        LogStep(reportWriter, workbookName, "Load", loadStopwatch.ElapsedMilliseconds);

                        // 2. Calculate formulas (if any)
                        var calcStopwatch = Stopwatch.StartNew();
                        workbook.CalculateFormula();
                        calcStopwatch.Stop();
                        LogStep(reportWriter, workbookName, "CalculateFormula", calcStopwatch.ElapsedMilliseconds);

                        // 3. Optional: iterate worksheets to simulate additional processing
                        var iterateStopwatch = Stopwatch.StartNew();
                        foreach (Worksheet sheet in workbook.Worksheets)
                        {
                            // Example: count non‑empty cells (lightweight operation)
                            int nonEmpty = 0;
                            foreach (Cell cell in sheet.Cells)
                            {
                                // Count cell as non‑empty if it contains a value
                                if (cell.Value != null) nonEmpty++;
                            }
                        }
                        iterateStopwatch.Stop();
                        LogStep(reportWriter, workbookName, "IterateWorksheets", iterateStopwatch.ElapsedMilliseconds);

                        // 4. Save workbook
                        string outputPath = Path.Combine(outputFolder, workbookName);
                        var saveStopwatch = Stopwatch.StartNew();
                        workbook.Save(outputPath, SaveFormat.Xlsx);
                        saveStopwatch.Stop();
                        LogStep(reportWriter, workbookName, "Save", saveStopwatch.ElapsedMilliseconds);

                        Console.WriteLine($"Finished processing {workbookName}");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error processing {workbookName}: {ex.Message}");
                        LogStep(reportWriter, workbookName, "Error", -1);
                    }
                }
            }

            Console.WriteLine($"Performance report written to: {reportPath}");
        }

        /// <summary>
        /// Writes a single step duration to the CSV report and also echoes to console.
        /// </summary>
        private static void LogStep(StreamWriter writer, string workbook, string step, long durationMs)
        {
            writer.WriteLine($"{workbook},{step},{durationMs}");
            if (durationMs >= 0)
                Console.WriteLine($"  {step}: {durationMs} ms");
            else
                Console.WriteLine($"  {step}: FAILED");
        }
    }
}