using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace FindVolatileFormulas
{
    class Program
    {
        // List of known volatile functions in Excel (case‑insensitive)
        private static readonly string[] VolatileFunctions = new string[]
        {
            "NOW()", "TODAY()", "RAND()", "RANDBETWEEN()", "OFFSET(", "INDIRECT(",
            "INFO(", "CELL(", "AREAS()", "ERROR.TYPE()", "GETPIVOTDATA(", "RTD(",
            "TRANSPOSE(", "HYPERLINK("
        };

        static void Main(string[] args)
        {
            try
            {
                // Determine the workbook file to process.
                // If a path is supplied as a command‑line argument it is used,
                // otherwise the program looks for "input.xlsx" in the current directory.
                string workbookPath = args.Length > 0 ? args[0] : "input.xlsx";

                if (!File.Exists(workbookPath))
                {
                    Console.WriteLine($"Error: Workbook file not found at \"{workbookPath}\".");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);

                // Collect addresses of cells that contain volatile formulas.
                List<string> volatileCellAddresses = new List<string>();

                // Iterate through each worksheet.
                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    Cells cells = worksheet.Cells;

                    // Iterate through each cell that actually contains data/formula.
                    // Using the EnumerateNonEmpty method is more efficient than iterating the whole grid.
                    foreach (Cell cell in cells)
                    {
                        // Skip cells without a formula.
                        if (string.IsNullOrEmpty(cell.Formula))
                            continue;

                        // Normalise the formula for case‑insensitive comparison.
                        string formulaUpper = cell.Formula.ToUpperInvariant();

                        // Check if the formula contains any volatile function.
                        foreach (string volatileFunc in VolatileFunctions)
                        {
                            // Some functions are identified by a trailing '(' (e.g., OFFSET()
                            // while others are whole words (e.g., NOW()). Using Contains works for both.
                            if (formulaUpper.Contains(volatileFunc.ToUpperInvariant()))
                            {
                                // Record the address in the form SheetName!CellName (e.g., Sheet1!B5)
                                volatileCellAddresses.Add($"{worksheet.Name}!{cell.Name}");
                                break; // No need to check other volatile functions for this cell.
                            }
                        }
                    }
                }

                // Output the results.
                Console.WriteLine("=== Volatile Formula Scan Report ===");
                Console.WriteLine($"Workbook: {Path.GetFullPath(workbookPath)}");
                Console.WriteLine($"Total worksheets scanned: {workbook.Worksheets.Count}");
                Console.WriteLine($"Cells with volatile formulas found: {volatileCellAddresses.Count}");
                Console.WriteLine();

                if (volatileCellAddresses.Count > 0)
                {
                    Console.WriteLine("List of cells containing volatile functions:");
                    foreach (string address in volatileCellAddresses)
                    {
                        Console.WriteLine(address);
                    }
                }
                else
                {
                    Console.WriteLine("No volatile formulas were detected in the workbook.");
                }

                // Optional: write the report to a text file next to the workbook.
                string reportPath = Path.Combine(Path.GetDirectoryName(workbookPath) ?? "", "VolatileFormulaReport.txt");
                try
                {
                    using (StreamWriter writer = new StreamWriter(reportPath, false))
                    {
                        writer.WriteLine("=== Volatile Formula Scan Report ===");
                        writer.WriteLine($"Workbook: {Path.GetFullPath(workbookPath)}");
                        writer.WriteLine($"Date: {DateTime.Now}");
                        writer.WriteLine($"Worksheets scanned: {workbook.Worksheets.Count}");
                        writer.WriteLine($"Volatile cells found: {volatileCellAddresses.Count}");
                        writer.WriteLine();

                        if (volatileCellAddresses.Count > 0)
                        {
                            writer.WriteLine("Cells with volatile functions:");
                            foreach (string address in volatileCellAddresses)
                            {
                                writer.WriteLine(address);
                            }
                        }
                        else
                        {
                            writer.WriteLine("No volatile formulas were detected.");
                        }
                    }

                    Console.WriteLine();
                    Console.WriteLine($"Report written to: {reportPath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Warning: Failed to write report file. {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unhandled exception: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}