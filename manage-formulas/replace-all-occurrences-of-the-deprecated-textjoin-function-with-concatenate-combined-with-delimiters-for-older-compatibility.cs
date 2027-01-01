using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace TextJoinReplacer
{
    class Program
    {
        /// <summary>
        /// Entry point. Expects two arguments:
        /// 1) Input Excel file path
        /// 2) Output Excel file path
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: TextJoinReplacer <input.xlsx> <output.xlsx>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            // Load workbook
            Workbook workbook = new Workbook(inputPath);

            // Iterate through all worksheets and cells
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;
                // Use the MaxDataColumn/Row to limit iteration to used range
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];
                        if (cell == null) continue;

                        string formula = cell.Formula;
                        if (string.IsNullOrEmpty(formula)) continue;

                        // Aspose.Cells stores formulas without the leading '=' in some cases,
                        // but to be safe we handle both.
                        string trimmedFormula = formula.TrimStart('=').Trim();

                        if (trimmedFormula.IndexOf("TEXTJOIN", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            string newFormula = ReplaceTextJoin(formula);
                            if (!string.Equals(formula, newFormula, StringComparison.Ordinal))
                            {
                                Console.WriteLine($"Replacing formula in {sheet.Name}!{cell.Name}:");
                                Console.WriteLine($"  Old: {formula}");
                                Console.WriteLine($"  New: {newFormula}");
                                cell.Formula = newFormula;
                            }
                        }
                    }
                }
            }

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to {outputPath}");
        }

        /// <summary>
        /// Replaces a TEXTJOIN formula with an equivalent CONCATENATE formula.
        /// This implementation handles the most common pattern:
        /// TEXTJOIN(delimiter, ignore_empty, text1, [text2, ...])
        /// It does NOT fully emulate ignore_empty = TRUE behavior; it simply joins all arguments.
        /// </summary>
        /// <param name="originalFormula">The original formula string (may start with '=')</param>
        /// <returns>The transformed formula string</returns>
        private static string ReplaceTextJoin(string originalFormula)
        {
            // Preserve leading '=' if present
            bool hasEquals = originalFormula.StartsWith("=");
            string formulaBody = hasEquals ? originalFormula.Substring(1) : originalFormula;

            // Regex to capture TEXTJOIN arguments (non-greedy up to the matching closing parenthesis)
            // This simple pattern works for most cases where parentheses are balanced inside arguments.
            var regex = new Regex(@"TEXTJOIN\s*\((?<args>[^)]*)\)", RegexOptions.IgnoreCase);
            var match = regex.Match(formulaBody);
            if (!match.Success)
                return originalFormula; // No match, return unchanged

            string argsContent = match.Groups["args"].Value;
            List<string> args = SplitArguments(argsContent);

            if (args.Count < 3)
                return originalFormula; // Not enough arguments to process

            string delimiter = args[0].Trim();
            string ignoreEmpty = args[1].Trim(); // Currently not used for logic
            List<string> textArgs = args.Skip(2).ToList();

            // Build CONCATENATE parts: text1, delimiter, text2, delimiter, ...
            List<string> concatParts = new List<string>();
            for (int i = 0; i < textArgs.Count; i++)
            {
                concatParts.Add(textArgs[i].Trim());

                if (i < textArgs.Count - 1)
                {
                    // Insert delimiter between items
                    concatParts.Add(delimiter);
                }
            }

            string newFormulaBody = $"CONCATENATE({string.Join(", ", concatParts)})";

            // Preserve any surrounding expression (e.g., =IF(TEXTJOIN(...), ...))
            // Replace only the matched TEXTJOIN portion.
            string newFormula = regex.Replace(formulaBody, newFormulaBody);
            if (hasEquals)
                newFormula = "=" + newFormula;

            return newFormula;
        }

        /// <summary>
        /// Splits a comma‑separated argument string while respecting quoted strings.
        /// Handles both double quotes (") and single quotes (') used in Excel formulas.
        /// </summary>
        private static List<string> SplitArguments(string args)
        {
            List<string> result = new List<string>();
            if (string.IsNullOrEmpty(args))
                return result;

            StringBuilder current = new StringBuilder();
            bool inDoubleQuotes = false;
            bool inSingleQuotes = false;
            int parenthesesDepth = 0;

            for (int i = 0; i < args.Length; i++)
            {
                char c = args[i];

                if (c == '"' && !inSingleQuotes)
                {
                    inDoubleQuotes = !inDoubleQuotes;
                }
                else if (c == '\'' && !inDoubleQuotes)
                {
                    inSingleQuotes = !inSingleQuotes;
                }
                else if (!inDoubleQuotes && !inSingleQuotes)
                {
                    if (c == '(') parenthesesDepth++;
                    else if (c == ')') parenthesesDepth--;
                }

                if (c == ',' && !inDoubleQuotes && !inSingleQuotes && parenthesesDepth == 0)
                {
                    result.Add(current.ToString());
                    current.Clear();
                }
                else
                {
                    current.Append(c);
                }
            }

            // Add the last segment
            result.Add(current.ToString());

            return result;
        }
    }
}