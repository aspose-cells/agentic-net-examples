using System;
using System.Collections.Generic;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace OffsetFormulaScanner
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Scans a workbook for formulas that use the OFFSET function and reports their volatility.
        /// </summary>
        /// <param name="args">
        /// args[0] (optional) – path to the Excel file to be scanned.
        /// If not supplied, the program looks for "input.xlsx" in the current directory.
        /// </param>
        static void Main(string[] args)
        {
            // Determine the workbook file path
            string workbookPath = args.Length > 0 ? args[0] : "input.xlsx";

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);

                // Prepare a list to hold discovered OFFSET formulas
                List<OffsetFormulaInfo> offsetFormulas = new List<OffsetFormulaInfo>();

                // Regular expression to detect OFFSET usage (case‑insensitive, allowing spaces)
                Regex offsetRegex = new Regex(@"\bOFFSET\s*\(", RegexOptions.IgnoreCase | RegexOptions.Compiled);

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Iterate through all cells that contain data (including formulas)
                    // Using the Cells iterator is efficient because it skips empty cells.
                    foreach (Cell cell in sheet.Cells)
                    {
                        // Check if the cell contains a formula
                        if (!cell.IsFormula) continue;

                        string formula = cell.Formula;

                        // Detect OFFSET function usage
                        if (offsetRegex.IsMatch(formula))
                        {
                            // Determine volatility.
                            // Excel defines OFFSET as a volatile function.
                            // Aspose.Cells also exposes Cell.IsVolatile (if available) – we use it when present.
                            bool isVolatile = true; // Default assumption for OFFSET

                            // Attempt to read the IsVolatile property via reflection to stay safe across SDK versions.
                            var isVolatileProp = cell.GetType().GetProperty("IsVolatile");
                            if (isVolatileProp != null && isVolatileProp.PropertyType == typeof(bool))
                            {
                                try
                                {
                                    isVolatile = (bool)isVolatileProp.GetValue(cell);
                                }
                                catch
                                {
                                    // If reflection fails, keep the default assumption.
                                }
                            }

                            offsetFormulas.Add(new OffsetFormulaInfo
                            {
                                SheetName = sheet.Name,
                                CellName = cell.Name,
                                Formula = formula,
                                IsVolatile = isVolatile
                            });
                        }
                    }
                }

                // Output results
                Console.WriteLine($"Scanned workbook: {Path.GetFileName(workbookPath)}");
                Console.WriteLine($"Total formulas containing OFFSET: {offsetFormulas.Count}");
                Console.WriteLine();

                foreach (var info in offsetFormulas)
                {
                    Console.WriteLine($"{info.SheetName}!{info.CellName}");
                    Console.WriteLine($"  Formula   : {info.Formula}");
                    Console.WriteLine($"  Volatile? : {(info.IsVolatile ? "Yes (OFFSET is a volatile function)" : "No (unexpected)")}");

                    Console.WriteLine();
                }

                if (offsetFormulas.Count == 0)
                {
                    Console.WriteLine("No OFFSET formulas were found in the workbook.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Simple DTO to hold information about a discovered OFFSET formula.
        /// </summary>
        private class OffsetFormulaInfo
        {
            public string SheetName { get; set; }
            public string CellName { get; set; }
            public string Formula { get; set; }
            public bool IsVolatile { get; set; }
        }
    }
}