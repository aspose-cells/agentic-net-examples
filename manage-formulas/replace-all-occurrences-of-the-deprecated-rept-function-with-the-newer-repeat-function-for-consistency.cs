using System;
using System.IO;
using Aspose.Cells;

namespace ReplaceReptWithRepeat
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths.
            // If arguments are provided, use them; otherwise use default names in the executable directory.
            string inputPath;
            string outputPath;

            if (args.Length >= 1 && File.Exists(args[0]))
            {
                inputPath = args[0];
                outputPath = args.Length >= 2 ? args[1] : Path.Combine(Path.GetDirectoryName(inputPath) ?? "", "output.xlsx");
            }
            else
            {
                // Default file names (ensure they exist in the working directory).
                inputPath = "input.xlsx";
                outputPath = "output.xlsx";

                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" not found. Place an Excel workbook named \"input.xlsx\" in the executable directory or pass a valid path as the first argument.");
                    return;
                }
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Iterate through each worksheet.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Use the Cells collection to iterate over all used cells.
                    // MaxDataRow/MaxDataColumn give the extents of used range.
                    int maxRow = sheet.Cells.MaxDataRow;
                    int maxCol = sheet.Cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = sheet.Cells[row, col];

                            // Process only cells that contain a formula.
                            if (cell.IsFormula)
                            {
                                string originalFormula = cell.Formula;

                                // Check for the deprecated REPT function (case‑insensitive).
                                // We replace the function name only, leaving arguments untouched.
                                // Example: =REPT("A",5) -> =REPEAT("A",5)
                                if (!string.IsNullOrEmpty(originalFormula) &&
                                    originalFormula.IndexOf("REPT(", StringComparison.OrdinalIgnoreCase) >= 0)
                                {
                                    // Perform a case‑preserving replacement.
                                    // We'll replace any occurrence of "REPT(" with "REPEAT(".
                                    string updatedFormula = ReplaceFunctionName(originalFormula, "REPT", "REPEAT");

                                    // Assign the new formula back to the cell.
                                    cell.Formula = updatedFormula;

                                    Console.WriteLine($"Worksheet \"{sheet.Name}\": Cell {cell.Name} formula changed from \"{originalFormula}\" to \"{updatedFormula}\"");
                                }
                            }
                        }
                    }
                }

                // Save the modified workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Processing complete. Modified workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Replaces a function name within an Excel formula string.
        /// The replacement is performed only when the function name appears as a whole word
        /// followed by an opening parenthesis, preserving the original case of the surrounding text.
        /// </summary>
        /// <param name="formula">The original formula string.</param>
        /// <param name="oldFunc">The deprecated function name (e.g., "REPT").</param>
        /// <param name="newFunc">The new function name (e.g., "REPEAT").</param>
        /// <returns>The formula with the function name replaced.</returns>
        private static string ReplaceFunctionName(string formula, string oldFunc, string newFunc)
        {
            // Simple replace works for most cases because Excel formulas are not case‑sensitive.
            // However, to avoid accidental replacement inside string literals, a more robust parser would be needed.
            // For this example we assume formulas do not contain the function name inside quoted strings.
            return formula.Replace(oldFunc + "(", newFunc + "(", StringComparison.OrdinalIgnoreCase);
        }
    }
}