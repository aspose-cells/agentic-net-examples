// Title: C# program to replace CONCATENATE with CONCAT in all formulas of an Excel workbook using Aspose.Cells
// Common Searches: Aspose.Cells replace CONCATENATE function with CONCAT in C# | How to update every Excel formula from CONCATENATE to CONCAT using .NET | Bulk modify Excel workbook formulas to modern CONCAT syntax with Aspose.Cells | C# regex to change CONCATENATE to CONCAT in workbook formulas | Recalculate workbook after changing Excel function names with Aspose.Cells
// Tags: formula function migration Aspose.Cells | bulk Excel formula replacement C# | case‑insensitive regex for Excel functions .NET | recalculate workbook after formula changes Aspose.Cells | save updated Excel file using Aspose.Cells

using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

// The example loads an Excel workbook with Aspose.Cells, iterates through each worksheet and cell, replaces any case‑insensitive occurrence of the CONCATENATE function with CONCAT using a regular expression, recalculates all formulas, and saves the modified workbook to the specified output path.
class Program
{
    /// <param name="args">
    /// args[0] - input Excel file path (required)
    /// args[1] - output Excel file path (optional, defaults to "output.xlsx" in the same folder)
    /// </param>
    static void Main(string[] args)
    {
        if (args == null || args.Length == 0)
        {
            Console.WriteLine("Usage: Program.exe <inputFilePath> [outputFilePath]");
            return;
        }

        string inputPath = args[0];
        string outputPath = args.Length > 1 ? args[1] : Path.Combine(Path.GetDirectoryName(inputPath) ?? "", "output.xlsx");

        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);
            Console.WriteLine($"Loaded workbook \"{inputPath}\" with {workbook.Worksheets.Count} worksheet(s).");

            int totalReplacements = 0;

            // Iterate through each worksheet
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;

                // Iterate through each cell that contains a formula
                foreach (Cell cell in cells)
                {
                    if (string.IsNullOrEmpty(cell.Formula))
                        continue;

                    string originalFormula = cell.Formula;

                    // Replace CONCATENATE with CONCAT (case‑insensitive)
                    string updatedFormula = ReplaceConcatenateWithConcat(originalFormula);

                    if (!originalFormula.Equals(updatedFormula, StringComparison.Ordinal))
                    {
                        cell.Formula = updatedFormula;
                        totalReplacements++;
                        Console.WriteLine($"Worksheet \"{sheet.Name}\": Updated cell {cell.Name} formula.");
                    }
                }
            }

            // Recalculate all formulas after the replacements
            workbook.CalculateFormula();

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Finished. Total formulas updated: {totalReplacements}");
            Console.WriteLine($"Saved updated workbook to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }

    /// <summary>
    /// Replaces every occurrence of the legacy CONCATENATE function with CONCAT.
    /// The replacement is performed using a case‑insensitive regular expression that
    /// matches the function name followed by optional whitespace and an opening parenthesis.
    /// </summary>
    /// <param name="formula">The original formula string.</param>
    /// <returns>The formula with CONCATENATE replaced by CONCAT.</returns>
    private static string ReplaceConcatenateWithConcat(string formula)
    {
        // (?i) makes the pattern case‑insensitive.
        // \s* allows any whitespace between the function name and '('.
        return Regex.Replace(formula, @"(?i)CONCATENATE\s*\(", "CONCAT(", RegexOptions.CultureInvariant);
    }
}
