// Title: Find and log Excel cells with calculation errors after evaluating formulas using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells how to list cells that return #DIV/0! after CalculateFormula | detect formula errors in an Excel workbook with Aspose.Cells and write them to a log file | retrieve addresses of error cells in .xlsx using Aspose.Cells API | scan used range for CellValueType.IsError in Aspose.Cells C# example | log worksheet name and cell address for calculation errors with Aspose.Cells
// Tags: Aspose.Cells calculation error detection | C# CellValueType.IsError handling | log error cell addresses with Aspose.Cells | evaluate workbook formulas using CalculateFormula | enumerate error cells in used range Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace CalculationErrorDetector
{
    // The example loads an Excel workbook with Aspose.Cells, runs CalculateFormula to evaluate all formulas, iterates each worksheet's used range, checks each cell's Type for CellValueType.IsError, collects the A1‑style addresses prefixed by the sheet name, prints them to the console, and writes the list to a configurable log file.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Please provide the path to the input workbook as the first argument.");
                return;
            }

            string inputPath = args[0];
            string logPath = args.Length > 1 ? args[1] : "CalculationErrors.log";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Evaluate all formulas in the workbook
                workbook.CalculateFormula();

                // Collect addresses of cells that contain calculation errors
                List<string> errorCellAddresses = new List<string>();

                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;

                    // Determine the used range to avoid scanning empty cells
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];

                            // A cell with an error will have its type set to IsError
                            if (cell.Type == CellValueType.IsError)
                            {
                                // cell.Name returns the address in A1 style (e.g., "B5")
                                string address = $"{sheet.Name}!{cell.Name}";
                                errorCellAddresses.Add(address);
                            }
                        }
                    }
                }

                // Output results
                if (errorCellAddresses.Count == 0)
                {
                    Console.WriteLine("No calculation errors were detected in the workbook.");
                }
                else
                {
                    Console.WriteLine("Cells containing calculation errors:");
                    foreach (string addr in errorCellAddresses)
                    {
                        Console.WriteLine(addr);
                    }

                    // Write to log file
                    try
                    {
                        File.WriteAllLines(logPath, errorCellAddresses);
                        Console.WriteLine($"Error cell addresses have been written to \"{logPath}\".");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to write log file: {ex.Message}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred while processing the workbook: {ex.Message}");
            }
        }
    }
}
