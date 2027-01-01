using System;
using System.IO;
using Aspose.Cells;

namespace FormulaErrorLogger
{
    class Program
    {
        /// <summary>
        /// Entry point of the console application.
        /// Expects a single argument: the full path to the Excel file to be processed.
        /// Generates a log file named "FormulaErrorLog.txt" in the same directory as the input file.
        /// </summary>
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args == null || args.Length != 1)
            {
                Console.WriteLine("Usage: FormulaErrorLogger <path-to-excel-file>");
                return;
            }

            string inputPath = args[0];

            // Verify that the input file exists before attempting to load it
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            // Determine log file path (same folder as the input file)
            string logPath = Path.Combine(
                Path.GetDirectoryName(inputPath) ?? Environment.CurrentDirectory,
                "FormulaErrorLog.txt");

            try
            {
                // Load the workbook inside a safe block
                Workbook workbook = new Workbook(inputPath);

                // Force calculation of all formulas so that error states are up‑to‑date
                workbook.CalculateFormula();

                // Open the log file for writing (overwrite any existing log)
                using (StreamWriter logWriter = new StreamWriter(logPath, false))
                {
                    // Write header
                    logWriter.WriteLine("=== Formula Error Log ===");
                    logWriter.WriteLine($"Source File : {Path.GetFileName(inputPath)}");
                    logWriter.WriteLine($"Generated On: {DateTime.Now:yyyy-MM-dd HH:mm:ss}");
                    logWriter.WriteLine();
                    logWriter.WriteLine("CellAddress\tErrorType\tTimestamp");
                    logWriter.WriteLine("-----------\t---------\t----------");

                    // Iterate through each worksheet
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        // Determine the used range to avoid scanning empty cells
                        int maxRow = sheet.Cells.MaxDataRow;
                        int maxCol = sheet.Cells.MaxDataColumn;

                        // If the sheet is completely empty, skip it
                        if (maxRow < 0 || maxCol < 0)
                            continue;

                        // Scan every cell within the used range
                        for (int row = 0; row <= maxRow; row++)
                        {
                            for (int col = 0; col <= maxCol; col++)
                            {
                                Cell cell = sheet.Cells[row, col];

                                // Only interested in cells that contain a formula
                                if (cell.IsFormula)
                                {
                                    // After calculation, a formula that results in an error has Type == IsError
                                    if (cell.Type == CellValueType.IsError)
                                    {
                                        string address = $"{sheet.Name}!{cell.Name}";
                                        // For error cells the string representation contains the error code (e.g., #DIV/0!)
                                        string errorType = cell.StringValue ?? "UnknownError";
                                        string timestamp = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");

                                        // Write a line to the log
                                        logWriter.WriteLine($"{address}\t{errorType}\t{timestamp}");
                                    }
                                }
                            }
                        }
                    }

                    logWriter.WriteLine();
                    logWriter.WriteLine("=== End of Log ===");
                }

                Console.WriteLine($"Formula error log has been created at: {logPath}");
            }
            catch (Exception ex)
            {
                // Any unexpected exception is written to the console and also appended to the log file
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
                try
                {
                    File.AppendAllText(
                        logPath,
                        $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] Unexpected exception: {ex}{Environment.NewLine}");
                }
                catch
                {
                    // If we cannot write to the log, there is nothing more we can do.
                }
            }
        }
    }
}