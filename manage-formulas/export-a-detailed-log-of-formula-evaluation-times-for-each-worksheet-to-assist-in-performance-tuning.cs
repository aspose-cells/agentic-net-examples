using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;

namespace FormulaEvaluationLogger
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Expects a single argument: the path to the Excel file to be processed.
        /// Generates a log file named "FormulaEvaluationLog.txt" in the same directory as the input file.
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length != 1)
            {
                Console.WriteLine("Usage: FormulaEvaluationLogger <excel-file-path>");
                return;
            }

            string inputPath = args[0];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: File not found - {inputPath}");
                return;
            }

            string logPath = Path.Combine(Path.GetDirectoryName(inputPath) ?? Environment.CurrentDirectory,
                                          "FormulaEvaluationLog.txt");

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Prepare the log file
                using (StreamWriter logWriter = new StreamWriter(logPath, false))
                {
                    logWriter.WriteLine($"Formula Evaluation Log");
                    logWriter.WriteLine($"Generated on: {DateTime.Now}");
                    logWriter.WriteLine($"Source file: {Path.GetFullPath(inputPath)}");
                    logWriter.WriteLine(new string('=', 60));
                    logWriter.WriteLine();

                    // Iterate through each worksheet
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        string sheetName = sheet.Name;
                        int formulaCount = CountFormulas(sheet);

                        Stopwatch sw = Stopwatch.StartNew();

                        // Calculate all formulas in the worksheet.
                        // Using default CalculationOptions; recursive = true to ensure cross‑sheet dependencies are resolved.
                        CalculationOptions calcOptions = new CalculationOptions();
                        sheet.CalculateFormula(calcOptions, true);

                        sw.Stop();

                        string line = $"Worksheet: \"{sheetName}\" | Formulas: {formulaCount} | Evaluation Time: {sw.ElapsedMilliseconds} ms";
                        Console.WriteLine(line);
                        logWriter.WriteLine(line);
                    }

                    logWriter.WriteLine();
                    logWriter.WriteLine("Log completed successfully.");
                }

                Console.WriteLine($"Log file written to: {logPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine($"StackTrace: {ex.StackTrace}");
            }
        }

        /// <summary>
        /// Counts the number of cells that contain a formula in the given worksheet.
        /// </summary>
        /// <param name="sheet">The worksheet to inspect.</param>
        /// <returns>The count of formula cells.</returns>
        private static int CountFormulas(Worksheet sheet)
        {
            int count = 0;
            Cells cells = sheet.Cells;

            // Iterate over the used range only for performance.
            int maxRow = cells.MaxDataRow;
            int maxCol = cells.MaxDataColumn;

            for (int row = 0; row <= maxRow; row++)
            {
                for (int col = 0; col <= maxCol; col++)
                {
                    Cell cell = cells[row, col];
                    if (cell != null && cell.IsFormula)
                    {
                        count++;
                    }
                }
            }

            return count;
        }
    }
}