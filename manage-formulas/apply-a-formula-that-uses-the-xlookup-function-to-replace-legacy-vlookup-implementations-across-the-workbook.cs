using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace XLookupReplacementDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input and output workbooks.
            // Adjust these paths as needed for your environment.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                // Verify that the input file exists to avoid FileNotFoundException.
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file '{inputPath}' not found.");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets in the workbook.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;

                    // Iterate through all used cells in the worksheet.
                    // Using the MaxDataRow and MaxDataColumn properties limits the loop to the populated area.
                    for (int row = 0; row <= cells.MaxDataRow; row++)
                    {
                        for (int col = 0; col <= cells.MaxDataColumn; col++)
                        {
                            Cell cell = cells[row, col];

                            // Process only cells that contain a formula.
                            if (cell.IsFormula && !string.IsNullOrEmpty(cell.Formula))
                            {
                                string formula = cell.Formula;

                                // Detect legacy VLOOKUP usage (case‑insensitive).
                                if (Regex.IsMatch(formula, @"\bVLOOKUP\s*\(", RegexOptions.IgnoreCase))
                                {
                                    string newFormula = ConvertVlookupToXlookup(formula);
                                    Console.WriteLine($"Replacing formula in {sheet.Name}!{cell.Name}:");
                                    Console.WriteLine($"  Old: {formula}");
                                    Console.WriteLine($"  New: {newFormula}");

                                    // Apply the new XLOOKUP formula to the cell.
                                    cell.Formula = newFormula;
                                }
                            }
                        }
                    }
                }

                // Recalculate all formulas after the replacements.
                workbook.CalculateFormula();

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }

        /// <summary>
        /// Converts a VLOOKUP formula string to an XLOOKUP formula string.
        /// This implementation performs a straightforward textual conversion:
        /// it replaces the function name and reorders arguments to match the
        /// most common XLOOKUP usage pattern. Complex cases (e.g., range_lookup,
        /// exact match handling) are not fully parsed; the method provides a
        /// functional placeholder that can be refined as needed.
        /// </summary>
        /// <param name="vlookupFormula">The original VLOOKUP formula (including the leading '=')</param>
        /// <returns>A formula string that uses XLOOKUP.</returns>
        private static string ConvertVlookupToXlookup(string vlookupFormula)
        {
            // Remove the leading '=' if present for easier parsing.
            string trimmed = vlookupFormula.TrimStart('=').Trim();

            // Regex to capture VLOOKUP arguments.
            // Groups: 1‑lookup_value, 2‑table_array, 3‑col_index_num, 4‑range_lookup (optional)
            string pattern = @"VLOOKUP\s*\(\s*([^,]+)\s*,\s*([^,]+)\s*,\s*([^,]+)\s*(?:,\s*([^,\)]+)\s*)?\)";
            Match match = Regex.Match(trimmed, pattern, RegexOptions.IgnoreCase);
            if (!match.Success)
            {
                // If parsing fails, fall back to a simple textual replacement.
                return "=" + Regex.Replace(trimmed, @"\bVLOOKUP\b", "XLOOKUP", RegexOptions.IgnoreCase);
            }

            string lookupValue = match.Groups[1].Value.Trim();
            string tableArray = match.Groups[2].Value.Trim();
            string colIndex = match.Groups[3].Value.Trim();
            string rangeLookup = match.Groups[4].Success ? match.Groups[4].Value.Trim() : "TRUE";

            // Determine match mode based on range_lookup argument.
            string matchMode = rangeLookup.Equals("FALSE", StringComparison.OrdinalIgnoreCase) ? "0" : "-1";

            // Build XLOOKUP formula.
            string xlookupFormula = $"XLOOKUP({lookupValue}, INDEX({tableArray},0,1), INDEX({tableArray},0,{colIndex}), \"\", {matchMode}, 1)";

            // Return the formula with the leading '='.
            return "=" + xlookupFormula;
        }
    }
}