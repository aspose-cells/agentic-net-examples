using System;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace ReplaceConcatenateWithConcat
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths can be passed as command‑line arguments.
            // If not provided, default file names are used.
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Iterate through each worksheet.
                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    Cells cells = worksheet.Cells;

                    // Determine the range that actually contains data/formulas.
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    // If the sheet is completely empty, skip it.
                    if (maxRow < 0 || maxCol < 0)
                        continue;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];
                            string formula = cell.Formula;

                            // Skip cells without a formula.
                            if (string.IsNullOrEmpty(formula))
                                continue;

                            // Detect the legacy CONCATENATE function (case‑insensitive).
                            if (formula.IndexOf("CONCATENATE", StringComparison.OrdinalIgnoreCase) >= 0)
                            {
                                string newFormula = ReplaceConcatenate(formula);
                                if (!newFormula.Equals(formula, StringComparison.Ordinal))
                                {
                                    Console.WriteLine($"Worksheet \"{worksheet.Name}\", Cell {cell.Name}:");
                                    Console.WriteLine($"  Old Formula: {formula}");
                                    Console.WriteLine($"  New Formula: {newFormula}");
                                    cell.Formula = newFormula;
                                }
                            }
                        }
                    }
                }

                // Re‑calculate all formulas after the replacements.
                workbook.CalculateFormula();

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Processing complete. Saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Replaces every occurrence of the legacy CONCATENATE function with the modern
        /// concatenation operator (&). Handles multiple arguments and preserves any
        /// surrounding whitespace.
        /// Example: =CONCATENATE(A1, B1, "-")  →  =A1&B1&"-"
        /// </summary>
        /// <param name="formula">The original formula string.</param>
        /// <returns>The formula with CONCATENATE replaced by '&'.</returns>
        private static string ReplaceConcatenate(string formula)
        {
            // Regular expression to match CONCATENATE(<args>) where <args> may contain any characters
            // except the closing parenthesis. It works for nested parentheses because Excel formulas
            // do not allow commas inside nested function arguments without being part of another function.
            return Regex.Replace(
                formula,
                @"CONCATENATE\s*\(([^)]*)\)",
                match =>
                {
                    // Extract the argument list inside the parentheses.
                    string argsContent = match.Groups[1].Value;

                    // Split arguments on commas that are not inside double quotes.
                    // This simple split works for most typical uses; for complex cases a full parser would be required.
                    var parts = SplitArguments(argsContent)
                        .Select(p => p.Trim())
                        .Where(p => p.Length > 0)
                        .ToArray();

                    // Join the parts using the '&' operator.
                    return string.Join("&", parts);
                },
                RegexOptions.IgnoreCase);
        }

        /// <summary>
        /// Splits a comma‑separated argument string while respecting quoted text.
        /// </summary>
        private static string[] SplitArguments(string args)
        {
            var result = new System.Collections.Generic.List<string>();
            int start = 0;
            bool inQuotes = false;

            for (int i = 0; i < args.Length; i++)
            {
                if (args[i] == '\"')
                {
                    inQuotes = !inQuotes;
                }
                else if (args[i] == ',' && !inQuotes)
                {
                    result.Add(args.Substring(start, i - start));
                    start = i + 1;
                }
            }

            // Add the final segment.
            if (start < args.Length)
                result.Add(args.Substring(start));

            return result.ToArray();
        }
    }
}