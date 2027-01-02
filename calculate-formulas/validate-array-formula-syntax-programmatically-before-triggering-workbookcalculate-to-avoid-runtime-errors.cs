using System;
using System.IO;
using Aspose.Cells;

namespace ArrayFormulaValidator
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Expects two command‑line arguments:
        ///   1. Path to the input Excel file.
        ///   2. Path where the calculated workbook should be saved (optional – if omitted the input file is overwritten).
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: ArrayFormulaValidator <input.xlsx> [output.xlsx]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length >= 2 ? args[1] : inputPath;

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: File not found – {inputPath}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Validate all array formulas before any calculation
                bool allValid = ValidateArrayFormulas(workbook);

                if (!allValid)
                {
                    Console.WriteLine("One or more array formulas are invalid. Calculation aborted.");
                    return;
                }

                // All formulas are syntactically correct – perform full calculation
                Console.WriteLine("All array formulas are valid. Performing workbook calculation...");
                workbook.CalculateFormula();

                // Save the calculated workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook calculated and saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }

        /// <summary>
        /// Scans every worksheet and cell for array formulas and validates their syntax.
        /// </summary>
        /// <param name="workbook">The workbook to validate.</param>
        /// <returns>True if every array formula is syntactically correct; otherwise false.</returns>
        private static bool ValidateArrayFormulas(Workbook workbook)
        {
            bool allValid = true;

            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;

                // Iterate through all used cells – this is more efficient than iterating the whole grid.
                foreach (Cell cell in cells)
                {
                    if (cell.IsArrayFormula)
                    {
                        // For array formulas the Formula property contains the raw formula string.
                        string arrayFormula = cell.Formula;

                        try
                        {
                            // Attempt to calculate the formula using default calculation options.
                            // If the formula is syntactically invalid, an exception will be thrown.
                            sheet.CalculateFormula(arrayFormula, new CalculationOptions());
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine(
                                $"Invalid array formula detected:\n" +
                                $"  Sheet   : {sheet.Name}\n" +
                                $"  Cell    : {cell.Name}\n" +
                                $"  Formula : {arrayFormula}\n" +
                                $"  Error   : {ex.Message}");

                            allValid = false;
                        }
                    }
                }
            }

            return allValid;
        }
    }
}