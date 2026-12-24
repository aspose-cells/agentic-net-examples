using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace ChooseFunctionReplacer
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: ChooseFunctionReplacer <input.xlsx> [output.xlsx]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length >= 2 ? args[1] : Path.Combine(
                Path.GetDirectoryName(inputPath) ?? "",
                Path.GetFileNameWithoutExtension(inputPath) + "_converted.xlsx");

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

                // Iterate through all worksheets and cells
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;
                    foreach (Cell cell in cells)
                    {
                        // Process only cells that contain a formula
                        if (!cell.IsFormula) continue;

                        string originalFormula = cell.Formula;
                        if (string.IsNullOrEmpty(originalFormula)) continue;

                        // Check for the presence of CHOOSE (case‑insensitive)
                        if (originalFormula.IndexOf("CHOOSE", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            string convertedFormula = ConvertChooseToIf(originalFormula);
                            if (!convertedFormula.Equals(originalFormula, StringComparison.Ordinal))
                            {
                                cell.Formula = convertedFormula;
                                anyChanges = true;
                                Console.WriteLine($"Converted cell {sheet.Name}!{cell.Name}:");
                                Console.WriteLine($"  From: {originalFormula}");
                                Console.WriteLine($"  To  : {convertedFormula}");
                            }
                        }
                    }
                }

                // Save the workbook if any changes were made
                if (anyChanges)
                {
                    workbook.Save(outputPath);
                    Console.WriteLine($"Conversion complete. Saved workbook to \"{outputPath}\".");
                }
                else
                {
                    Console.WriteLine("No CHOOSE functions were found. No changes made.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Converts all occurrences of the CHOOSE function in a formula string
        /// to an equivalent nested IF expression.
        /// </summary>
        /// <param name="formula">The original formula (including leading '=')</param>
        /// <returns>The formula with CHOOSE replaced by nested IFs.</returns>
        private static string ConvertChooseToIf(string formula)
        {
            // Work on a copy to avoid modifying the original string while searching
            string result = formula;
            int searchStart = 0;

            while (true)
            {
                int choosePos = result.IndexOf("CHOOSE", searchStart, StringComparison.OrdinalIgnoreCase);
                if (choosePos == -1) break;

                int openParen = result.IndexOf('(', choosePos);
                if (openParen == -1) break;

                int closeParen = FindMatchingParenthesis(result, openParen);
                if (closeParen == -1) break;

                string inside = result.Substring(openParen + 1, closeParen - openParen - 1);
                string[] args = SplitArguments(inside);
                if (args.Length < 2)
                {
                    // Not a valid CHOOSE usage; skip this occurrence
                    searchStart = closeParen + 1;
                    continue;
                }

                string indexExpr = args[0].Trim();
                string[] valueExprs = new string[args.Length - 1];
                for (int i = 1; i < args.Length; i++)
                    valueExprs[i - 1] = args[i].Trim();

                string nestedIf = BuildNestedIf(indexExpr, valueExprs);
                // Replace the whole CHOOSE(...) segment with the new expression
                result = result.Substring(0, choosePos) + nestedIf + result.Substring(closeParen + 1);
                // Continue searching after the newly inserted text
                searchStart = choosePos + nestedIf.Length;
            }

            return result;
        }

        /// <summary>
        /// Finds the position of the matching closing parenthesis for the opening
        /// parenthesis at startPos. Returns -1 if not found.
        /// </summary>
        private static int FindMatchingParenthesis(string text, int startPos)
        {
            int depth = 0;
            for (int i = startPos; i < text.Length; i++)
            {
                if (text[i] == '(') depth++;
                else if (text[i] == ')')
                {
                    depth--;
                    if (depth == 0) return i;
                }
            }
            return -1; // No matching parenthesis
        }

        /// <summary>
        /// Splits a comma‑separated argument list while respecting nested parentheses.
        /// </summary>
        private static string[] SplitArguments(string args)
        {
            List<string> parts = new List<string>();
            StringBuilder current = new StringBuilder();
            int depth = 0;

            for (int i = 0; i < args.Length; i++)
            {
                char c = args[i];
                if (c == ',' && depth == 0)
                {
                    parts.Add(current.ToString());
                    current.Clear();
                }
                else
                {
                    if (c == '(') depth++;
                    else if (c == ')') depth--;
                    current.Append(c);
                }
            }
            parts.Add(current.ToString()); // Add the last part
            return parts.ToArray();
        }

        /// <summary>
        /// Builds a nested IF expression equivalent to CHOOSE(index, v1, v2, ..., vn).
        /// </summary>
        private static string BuildNestedIf(string indexExpr, string[] values)
        {
            // Base case: only one value left
            if (values.Length == 1)
                return values[0];

            // Build IF(indexExpr=1, value1, IF(indexExpr=2, value2, ...))
            StringBuilder sb = new StringBuilder();
            sb.Append("IF(");
            sb.Append(indexExpr);
            sb.Append("=1,");
            sb.Append(values[0]);
            sb.Append(",");

            // Recursively build the rest, decrementing the comparison number each level
            string innerIf = BuildNestedIfRecursive(indexExpr, values, 2);
            sb.Append(innerIf);
            sb.Append(")");
            return sb.ToString();
        }

        private static string BuildNestedIfRecursive(string indexExpr, string[] values, int position)
        {
            if (position > values.Length)
            {
                // If index is out of range, return an empty string or a default value.
                // Here we return an empty string which Excel will treat as 0.
                return "\"\"";
            }

            if (position == values.Length)
            {
                // Last value – no further nesting needed
                return $"IF({indexExpr}={position},{values[position - 1]},\"\")";
            }

            // Build the nested IF for the current position
            return $"IF({indexExpr}={position},{values[position - 1]},{BuildNestedIfRecursive(indexExpr, values, position + 1)})";
        }
    }
}