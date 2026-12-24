using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace FormulaUpdater
{
    class Program
    {
        /// <summary>
        /// Mapping of deprecated function names to their recommended alternatives.
        /// Add entries here as new deprecations are discovered.
        /// </summary>
        private static readonly Dictionary<string, string> DeprecatedFunctions = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            // Example: German localized function "SUMME" is deprecated in favor of the English "SUM"
            { "SUMME", "SUM" },

            // Add other deprecated functions here, e.g.:
            // { "OLDFUNC", "NEWFUNC" },
        };

        static void Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: FormulaUpdater <input.xlsx> <output.xlsx>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                bool anyChanges = false;

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;
                    // Iterate through all used cells to reduce overhead
                    foreach (Cell cell in cells)
                    {
                        if (!cell.IsFormula) continue;

                        string originalFormula = cell.Formula;
                        string updatedFormula = ReplaceDeprecatedFunctions(originalFormula);

                        if (!originalFormula.Equals(updatedFormula, StringComparison.Ordinal))
                        {
                            Console.WriteLine($"Worksheet \"{sheet.Name}\": Updating cell {cell.Name} formula.");
                            Console.WriteLine($"   Old: {originalFormula}");
                            Console.WriteLine($"   New: {updatedFormula}");
                            cell.Formula = updatedFormula;
                            anyChanges = true;
                        }
                    }
                }

                if (anyChanges)
                {
                    // Recalculate to ensure new formulas are evaluated correctly
                    workbook.CalculateFormula();

                    // Save the updated workbook
                    workbook.Save(outputPath);
                    Console.WriteLine($"Successfully saved updated workbook to \"{outputPath}\".");
                }
                else
                {
                    Console.WriteLine("No deprecated functions were found. Workbook was not modified.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Replaces any deprecated function names found in the formula string with their recommended alternatives.
        /// </summary>
        /// <param name="formula">The original formula string (including leading '=')</param>
        /// <returns>The formula string with replacements applied.</returns>
        private static string ReplaceDeprecatedFunctions(string formula)
        {
            if (string.IsNullOrEmpty(formula))
                return formula;

            // Ensure we work with the part after the leading '=' if present
            string prefix = "";
            string core = formula;

            if (formula.StartsWith("="))
            {
                prefix = "=";
                core = formula.Substring(1);
            }

            // Simple token replacement respecting word boundaries.
            // This approach works for most cases but may need refinement for complex formulas.
            foreach (var kvp in DeprecatedFunctions)
            {
                string deprecated = kvp.Key;
                string replacement = kvp.Value;

                // Replace only when the deprecated name appears as a function name (followed by '(')
                // Use case‑insensitive comparison.
                int startIndex = 0;
                while (true)
                {
                    int idx = core.IndexOf(deprecated, startIndex, StringComparison.OrdinalIgnoreCase);
                    if (idx == -1) break;

                    // Verify that the match is a function name (next non‑space char is '(')
                    int afterIdx = idx + deprecated.Length;
                    while (afterIdx < core.Length && char.IsWhiteSpace(core[afterIdx]))
                        afterIdx++;

                    if (afterIdx < core.Length && core[afterIdx] == '(')
                    {
                        // Perform replacement preserving original case pattern (optional)
                        core = core.Substring(0, idx) + replacement + core.Substring(idx + deprecated.Length);
                        startIndex = idx + replacement.Length;
                    }
                    else
                    {
                        startIndex = afterIdx;
                    }
                }
            }

            return prefix + core;
        }
    }
}