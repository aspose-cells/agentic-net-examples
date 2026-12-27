using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Aspose.Cells;

namespace VolatileFormulaScanner
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Expects the first command‑line argument to be the path of the Excel workbook to analyse.
        /// If no argument is supplied, the program looks for "input.xlsx" in the current directory.
        /// </summary>
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Resolve input file
            // -----------------------------------------------------------------
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";

            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            // -----------------------------------------------------------------
            // 2. Load workbook
            // -----------------------------------------------------------------
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error loading workbook: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 3. Scan all worksheets for volatile formulas
            // -----------------------------------------------------------------
            var volatileFormulas = new List<VolatileFormulaInfo>();

            try
            {
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;

                    // Iterate only over cells that actually contain a formula
                    foreach (Cell cell in cells)
                    {
                        if (!cell.IsFormula) continue;

                        string formula = cell.Formula ?? string.Empty;
                        var volatileFuncs = GetVolatileFunctionNames(formula).ToList();

                        if (volatileFuncs.Count > 0)
                        {
                            volatileFormulas.Add(new VolatileFormulaInfo
                            {
                                SheetName = sheet.Name,
                                CellName = cell.Name,          // e.g. "B5"
                                Formula = formula,
                                VolatileFunctions = volatileFuncs
                            });
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error while scanning formulas: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 4. Output results
            // -----------------------------------------------------------------
            if (volatileFormulas.Count == 0)
            {
                Console.WriteLine("No volatile formulas were found in the workbook.");
                return;
            }

            Console.WriteLine("Volatile formulas detected:");
            Console.WriteLine(new string('=', 80));

            foreach (var info in volatileFormulas)
            {
                Console.WriteLine($"Sheet   : {info.SheetName}");
                Console.WriteLine($"Cell    : {info.CellName}");
                Console.WriteLine($"Formula : {info.Formula}");
                Console.WriteLine($"Volatile Functions : {string.Join(", ", info.VolatileFunctions)}");
                Console.WriteLine(new string('-', 80));
            }

            // Optional: write to a log file in the same folder as the input workbook
            string logPath = Path.Combine(Path.GetDirectoryName(Path.GetFullPath(inputPath)) ?? "", "VolatileFormulasLog.txt");
            try
            {
                using (StreamWriter writer = new StreamWriter(logPath, false))
                {
                    writer.WriteLine("Volatile formulas report");
                    writer.WriteLine($"Generated on: {DateTime.Now}");
                    writer.WriteLine(new string('=', 80));

                    foreach (var info in volatileFormulas)
                    {
                        writer.WriteLine($"Sheet   : {info.SheetName}");
                        writer.WriteLine($"Cell    : {info.CellName}");
                        writer.WriteLine($"Formula : {info.Formula}");
                        writer.WriteLine($"Volatile Functions : {string.Join(", ", info.VolatileFunctions)}");
                        writer.WriteLine(new string('-', 80));
                    }
                }

                Console.WriteLine($"Report written to \"{logPath}\"");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to write log file: {ex.Message}");
            }
        }

        /// <summary>
        /// Extracts the names of volatile functions used in a formula.
        /// The method performs a simple case‑insensitive search based on a known list of volatile functions.
        /// </summary>
        private static IEnumerable<string> GetVolatileFunctionNames(string formula)
        {
            if (string.IsNullOrEmpty(formula))
                yield break;

            string[] knownVolatile = new[]
            {
                "NOW", "TODAY", "RAND", "RANDBETWEEN", "OFFSET", "INDIRECT",
                "INFO", "CELL", "AREAS", "ERROR.TYPE", "GET.CELL"
            };

            string formulaUpper = formula.ToUpperInvariant();

            foreach (string func in knownVolatile)
            {
                if (formulaUpper.Contains(func + "("))
                    yield return func;
            }
        }

        /// <summary>
        /// Simple DTO to hold information about a volatile formula.
        /// </summary>
        private class VolatileFormulaInfo
        {
            public string SheetName { get; set; } = string.Empty;
            public string CellName { get; set; } = string.Empty;
            public string Formula { get; set; } = string.Empty;
            public List<string> VolatileFunctions { get; set; } = new List<string>();
        }
    }
}