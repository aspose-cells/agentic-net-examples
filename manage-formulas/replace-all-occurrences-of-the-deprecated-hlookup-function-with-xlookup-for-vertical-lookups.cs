using System;
using System.IO;
using Aspose.Cells;

namespace ReplaceHlookupWithXlookup
{
    class Program
    {
        /// <summary>
        /// Replaces all occurrences of the deprecated HLOOKUP function with XLOOKUP in a workbook.
        /// The replacement is a simple textual substitution of the function name.
        /// For more accurate semantic conversion, a custom formula builder would be required.
        /// </summary>
        /// <param name="args">
        /// args[0] (optional) – Path to the source Excel file.
        /// args[1] (optional) – Path where the modified workbook will be saved.
        /// </param>
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Iterate through all cells that contain formulas
                    foreach (Cell cell in sheet.Cells)
                    {
                        if (!string.IsNullOrEmpty(cell.Formula))
                        {
                            // Check for HLOOKUP (case‑insensitive)
                            if (cell.Formula.IndexOf("HLOOKUP", StringComparison.OrdinalIgnoreCase) >= 0)
                            {
                                string originalFormula = cell.Formula;
                                // Simple textual replacement of the function name
                                string newFormula = ReplaceHlookupWithXlookup(originalFormula);
                                cell.Formula = newFormula;

                                Console.WriteLine($"Replaced formula in sheet \"{sheet.Name}\", cell {cell.Name}:");
                                Console.WriteLine($"  Old: {originalFormula}");
                                Console.WriteLine($"  New: {newFormula}");
                            }
                        }
                    }
                }

                // Recalculate all formulas to ensure the new XLOOKUP functions are evaluated
                workbook.CalculateFormula();

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Performs a case‑insensitive replacement of the HLOOKUP function name with XLOOKUP.
        /// This method keeps the original argument list unchanged.
        /// </summary>
        /// <param name="formula">The original cell formula.</param>
        /// <returns>The formula with HLOOKUP replaced by XLOOKUP.</returns>
        private static string ReplaceHlookupWithXlookup(string formula)
        {
            // Preserve the original case of the surrounding text while swapping the function name.
            // We locate the first occurrence of "HLOOKUP" (any case) and replace only that token.
            int index = formula.IndexOf("HLOOKUP", StringComparison.OrdinalIgnoreCase);
            if (index < 0)
                return formula; // No occurrence found

            // Build the new formula
            string before = formula.Substring(0, index);
            string after = formula.Substring(index + "HLOOKUP".Length);
            return before + "XLOOKUP" + after;
        }
    }
}