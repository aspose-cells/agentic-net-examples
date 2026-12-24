using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace AsposeCellsDateValueReplacement
{
    class Program
    {
        // Regex to find DATEVALUE function calls in a formula.
        // Captures the argument inside the parentheses, handling quoted strings or unquoted values.
        private static readonly Regex DateValueRegex = new Regex(
            @"DATEVALUE\s*\(\s*(?<arg>(""[^""]*""|'[^']*'|[^)]+))\s*\)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        static void Main(string[] args)
        {
            // Input and output file paths. Adjust as needed.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);
                int totalReplacements = 0;

                // Iterate through all worksheets.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Get the used range to limit iteration to cells that actually contain data/formulas.
                    Aspose.Cells.Range usedRange = sheet.Cells.MaxDisplayRange;

                    int startRow = usedRange.FirstRow;
                    int endRow = usedRange.FirstRow + usedRange.RowCount - 1;
                    int startCol = usedRange.FirstColumn;
                    int endCol = usedRange.FirstColumn + usedRange.ColumnCount - 1;

                    for (int row = startRow; row <= endRow; row++)
                    {
                        for (int col = startCol; col <= endCol; col++)
                        {
                            Cell cell = sheet.Cells[row, col];

                            // Process only cells that have a formula.
                            if (!string.IsNullOrEmpty(cell.Formula))
                            {
                                string originalFormula = cell.Formula;

                                // Replace all DATEVALUE occurrences using a MatchEvaluator.
                                string newFormula = DateValueRegex.Replace(originalFormula, match =>
                                {
                                    string arg = match.Groups["arg"].Value.Trim();

                                    // Remove surrounding quotes if present.
                                    if ((arg.StartsWith("\"") && arg.EndsWith("\"")) ||
                                        (arg.StartsWith("'") && arg.EndsWith("'")))
                                    {
                                        arg = arg.Substring(1, arg.Length - 2);
                                    }

                                    // Try to parse the argument as a date.
                                    if (DateTime.TryParse(arg, out DateTime dt))
                                    {
                                        totalReplacements++;
                                        // Return a DATE(year, month, day) literal.
                                        return $"DATE({dt.Year},{dt.Month},{dt.Day})";
                                    }
                                    else
                                    {
                                        // If parsing fails, keep the original DATEVALUE call.
                                        Console.WriteLine($"Warning: Unable to parse date argument \"{arg}\" in cell {cell.Name}. Leaving DATEVALUE unchanged.");
                                        return match.Value;
                                    }
                                });

                                // If the formula changed, assign the new formula back to the cell.
                                if (!newFormula.Equals(originalFormula, StringComparison.Ordinal))
                                {
                                    cell.Formula = newFormula;
                                    Console.WriteLine($"Updated cell {cell.Name} in sheet \"{sheet.Name}\":");
                                    Console.WriteLine($"    Old: {originalFormula}");
                                    Console.WriteLine($"    New: {newFormula}");
                                }
                            }
                        }
                    }
                }

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Processing complete. Total DATEVALUE replacements: {totalReplacements}");
                Console.WriteLine($"Modified workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}