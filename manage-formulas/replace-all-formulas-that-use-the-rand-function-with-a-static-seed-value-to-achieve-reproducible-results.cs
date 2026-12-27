using System;
using System.Globalization;
using Aspose.Cells;

namespace ReplaceRandFormulas
{
    class Program
    {
        /// <summary>
        /// Replaces every occurrence of the RAND() function in workbook formulas with a static seed value.
        /// Usage: ReplaceRandFormulas.exe <input.xlsx> <output.xlsx> <seed>
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length != 3)
            {
                Console.WriteLine("Incorrect number of arguments.");
                Console.WriteLine("Usage: ReplaceRandFormulas.exe <input.xlsx> <output.xlsx> <seed>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];
            string seedText = args[2];

            if (!double.TryParse(seedText, NumberStyles.Any, CultureInfo.InvariantCulture, out double seed))
            {
                Console.WriteLine($"Unable to parse seed value '{seedText}' as a number.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Prepare the seed string for replacement (invariant culture, no thousands separator)
                string seedString = seed.ToString(CultureInfo.InvariantCulture);

                int totalReplacements = 0;

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Determine the used range to avoid scanning the entire sheet
                    int maxRow = sheet.Cells.MaxDataRow;
                    int maxCol = sheet.Cells.MaxDataColumn;

                    // If the sheet is empty, skip it
                    if (maxRow < 0 || maxCol < 0)
                        continue;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = sheet.Cells[row, col];

                            // Process only cells that contain a formula
                            if (!cell.IsFormula)
                                continue;

                            string formula = cell.Formula;

                            if (string.IsNullOrEmpty(formula))
                                continue;

                            // Check for RAND() (case‑insensitive)
                            if (formula.IndexOf("RAND()", StringComparison.OrdinalIgnoreCase) >= 0)
                            {
                                // Replace every occurrence of RAND() with the static seed value
                                string newFormula = ReplaceRandWithSeed(formula, seedString);

                                // If the new formula is just a numeric constant, store it as a value
                                if (IsPureNumericFormula(newFormula, out double numericValue))
                                {
                                    cell.PutValue(numericValue);
                                }
                                else
                                {
                                    cell.Formula = newFormula;
                                }

                                totalReplacements++;
                            }
                        }
                    }
                }

                // Recalculate the workbook to ensure dependent formulas are updated
                workbook.CalculateFormula();

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Processing complete. Replaced {totalReplacements} RAND() occurrences.");
                Console.WriteLine($"Saved updated workbook to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Replaces all case‑insensitive occurrences of RAND() in a formula string with the provided seed string.
        /// </summary>
        private static string ReplaceRandWithSeed(string formula, string seedString)
        {
            // Use invariant culture for consistent replacement
            return formula.Replace("RAND()", seedString, StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// Determines whether a formula string represents a pure numeric constant (e.g., "=123.45").
        /// If true, returns the numeric value.
        /// </summary>
        private static bool IsPureNumericFormula(string formula, out double value)
        {
            value = 0;
            // Trim leading/trailing whitespace
            string trimmed = formula.Trim();

            // Must start with '='
            if (!trimmed.StartsWith("="))
                return false;

            // Remove the leading '='
            string numericPart = trimmed.Substring(1).Trim();

            // Attempt to parse the remaining part as a double using invariant culture
            return double.TryParse(numericPart, NumberStyles.Any, CultureInfo.InvariantCulture, out value);
        }
    }
}