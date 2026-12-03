// Title: Find and list addresses of cells containing volatile Excel formulas using Aspose.Cells in C#
// Common Searches: C# code to locate cells with volatile functions like NOW or RAND using Aspose.Cells | How to enumerate Excel cells that contain volatile formulas in a .NET application | Aspose.Cells scan workbook for volatile functions and output cell references | Retrieve addresses of cells with volatile Excel formulas in C# | Detect volatile functions in Excel worksheets with Aspose.Cells API
// Tags: volatile function detection Aspose.Cells | list cell addresses volatile formulas C# | scan workbook for volatile Excel functions Aspose | enumerate volatile formula cells .NET | Aspose.Cells formula analysis volatile functions

using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace VolatileFormulaFinder
{
    // The example loads an Excel workbook with Aspose.Cells, iterates through each worksheet's used range, checks every formula cell for known volatile functions (NOW, TODAY, RAND, RANDBETWEEN, OFFSET, INDIRECT, INFO, CELL, AREAS), records matching cells' addresses in "SheetName!A1" format, and prints the total count followed by each address.
    class Program
    {
        // List of known volatile functions in Excel (case‑insensitive)
        private static readonly string[] VolatileFunctions = new[]
        {
            "NOW",
            "TODAY",
            "RAND",
            "RANDBETWEEN",
            "OFFSET",
            "INDIRECT",
            "INFO",
            "CELL",
            "AREAS"
        };

        static void Main(string[] args)
        {
            // Expect the path to the workbook as the first argument
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: VolatileFormulaFinder <path-to-workbook>");
                return;
            }

            string workbookPath = args[0];

            if (!System.IO.File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: File not found -> {workbookPath}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);

                // Store addresses of cells that contain volatile formulas
                List<string> volatileCellAddresses = new List<string>();

                // Iterate through each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;

                    // Determine the range to scan. MaxDataRow/Column cover cells with data or formulas.
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    // If the sheet is completely empty, skip it
                    if (maxRow < 0 || maxCol < 0)
                        continue;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];

                            // Skip cells that do not contain a formula
                            if (!cell.IsFormula)
                                continue;

                            string formula = cell.Formula;

                            if (string.IsNullOrEmpty(formula))
                                continue;

                            if (ContainsVolatileFunction(formula))
                            {
                                // Build address in the form SheetName!A1
                                string address = $"{sheet.Name}!{cell.Name}";
                                volatileCellAddresses.Add(address);
                            }
                        }
                    }
                }

                // Output results
                Console.WriteLine($"Total cells with volatile formulas: {volatileCellAddresses.Count}");
                foreach (string addr in volatileCellAddresses)
                {
                    Console.WriteLine(addr);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="formula">The formula text (e.g., "=NOW()")</param>
        /// <returns>True if a volatile function is present; otherwise false.</returns>
        private static bool ContainsVolatileFunction(string formula)
        {
            // Remove leading '=' if present for easier searching
            string trimmed = formula.StartsWith("=") ? formula.Substring(1) : formula;

            foreach (string func in VolatileFunctions)
            {
                // Look for function name followed by '(' to avoid false positives (e.g., "NOWHERE")
                if (trimmed.IndexOf(func + "(", StringComparison.OrdinalIgnoreCase) >= 0)
                    return true;
            }

            return false;
        }
    }
}
