// Title: How to locate and list INDIRECT formulas in an Excel workbook using Aspose.Cells for C# and evaluate their performance impact
// Common Searches: C# code to scan an Excel file for cells that use the INDIRECT function with Aspose.Cells | detect volatile INDIRECT formulas in a .xlsx workbook using Aspose.Cells .NET | list cell addresses of INDIRECT formulas and assess calculation speed in C# | Aspose.Cells example for enumerating formulas containing INDIRECT and reporting performance concerns | programmatically identify performance‑heavy INDIRECT functions in Excel via Aspose.Cells
// Tags: Aspose.Cells enumerate INDIRECT formulas | C# detect volatile Excel functions | scan .xlsx for INDIRECT using Aspose.Cells | performance impact of volatile functions in .NET Excel processing | list formula locations Aspose.Cells C#

using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace IndirectFormulaScanner
{
    // The sample loads an Excel workbook with Aspose.Cells, iterates through each worksheet's used cells, checks each formula for the INDIRECT function (case‑insensitive), records the sheet name, cell address, and formula, and prints a summary. It also notes that INDIRECT is a volatile function that can degrade calculation speed in large workbooks and includes optional code to trigger a full recalculation for demonstration.
    class Program
    {
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            if (args.Length != 1)
            {
                Console.WriteLine("Usage: IndirectFormulaScanner <excel-file-path>");
                return;
            }

            string filePath = args[0];

            // Load the workbook. If the file does not exist or is corrupted, an exception will be thrown.
            Workbook workbook;
            try
            {
                workbook = new Workbook(filePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook \"{filePath}\": {ex.Message}");
                return;
            }

            // List to hold information about cells that contain INDIRECT formulas.
            var indirectFormulas = new List<(string SheetName, string CellName, string Formula)>();

            // Iterate through each worksheet.
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Access the Cells collection of the current worksheet.
                Cells cells = sheet.Cells;

                // Iterate over all used cells only (more efficient than scanning the whole grid).
                foreach (Cell cell in cells)
                {
                    // Only interested in cells that actually contain a formula.
                    if (cell.IsFormula)
                    {
                        string formula = cell.Formula;

                        // Check for the presence of the INDIRECT function (case‑insensitive).
                        if (!string.IsNullOrEmpty(formula) &&
                            formula.IndexOf("INDIRECT", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            indirectFormulas.Add((sheet.Name, cell.Name, formula));
                        }
                    }
                }
            }

            // Output results.
            Console.WriteLine($"Scanned workbook: {filePath}");
            Console.WriteLine($"Total worksheets: {workbook.Worksheets.Count}");
            Console.WriteLine($"Found {indirectFormulas.Count} formula(s) using INDIRECT.\n");

            foreach (var entry in indirectFormulas)
            {
                Console.WriteLine($"Sheet: {entry.SheetName}");
                Console.WriteLine($"Cell : {entry.CellName}");
                Console.WriteLine($"Formula: {entry.Formula}");
                Console.WriteLine("Impact : INDIRECT is a volatile function. Each occurrence forces a full recalculation of dependent cells whenever any cell changes, which can significantly degrade calculation performance in large workbooks.");
                Console.WriteLine(new string('-', 80));
            }

            if (indirectFormulas.Count == 0)
            {
                Console.WriteLine("No INDIRECT formulas were detected. Your workbook is unlikely to suffer from INDIRECT‑related performance issues.");
            }

            // Optional: force a full calculation to demonstrate performance impact (comment out for large files).
            // Console.WriteLine("\nRunning full workbook calculation to illustrate potential slowdown...");
            // var calcOptions = new CalculationOptions { Recursive = true };
            // workbook.CalculateFormula(calcOptions);
            // Console.WriteLine("Calculation completed.");
        }
    }
}
