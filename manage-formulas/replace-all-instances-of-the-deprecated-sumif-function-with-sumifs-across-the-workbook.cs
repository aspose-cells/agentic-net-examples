using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

class Program
{
    /// <summary>
    /// Replaces all deprecated SUMIF functions with SUMIFS in the given workbook.
    /// </summary>
    /// <param name="inputPath">Path to the source Excel file.</param>
    /// <param name="outputPath">Path where the modified workbook will be saved.</param>
    static void ReplaceSumIfWithSumIfs(string inputPath, string outputPath)
    {
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        // Load the workbook
        Workbook workbook;
        try
        {
            workbook = new Workbook(inputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load workbook: {ex.Message}");
            return;
        }

        // Regular expression to locate SUMIF calls.
        // Captures: 1 = range, 2 = criteria, 3 = optional sum_range
        string pattern = @"(?i)SUMIF\s*\(\s*([^,]+?)\s*,\s*([^,]+?)\s*(?:,\s*([^,\)]+?)\s*)?\)";
        int totalReplacements = 0;

        // Iterate through all worksheets and cells
        foreach (Worksheet sheet in workbook.Worksheets)
        {
            Cells cells = sheet.Cells;
            // Use the cell iterator for efficiency
            foreach (Cell cell in cells)
            {
                if (cell == null || string.IsNullOrEmpty(cell.Formula))
                    continue;

                string originalFormula = cell.Formula;

                // Perform replacement using a MatchEvaluator to build the SUMIFS syntax
                string replacedFormula = Regex.Replace(originalFormula, pattern, match =>
                {
                    string range = match.Groups[1].Value.Trim();
                    string criteria = match.Groups[2].Value.Trim();
                    string sumRange = match.Groups[3].Success ? match.Groups[3].Value.Trim() : range;

                    // Build the new SUMIFS formula (preserve any leading "=" if present)
                    string prefix = originalFormula.StartsWith("=") ? "=" : "";
                    string newFormulaBody = $"SUMIFS({sumRange},{range},{criteria})";
                    totalReplacements++;
                    return prefix + newFormulaBody;
                }, RegexOptions.IgnoreCase);

                // If a change occurred, assign the new formula back to the cell
                if (!originalFormula.Equals(replacedFormula, StringComparison.Ordinal))
                {
                    cell.Formula = replacedFormula;
                }
            }
        }

        // Save the modified workbook
        try
        {
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            Console.WriteLine($"Total SUMIF occurrences replaced: {totalReplacements}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }

    static void Main(string[] args)
    {
        // Expect two arguments: input file and output file.
        // If not provided, use default names in the current directory.
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

        Console.WriteLine("=== SUMIF to SUMIFS Converter ===");
        Console.WriteLine($"Input : {inputPath}");
        Console.WriteLine($"Output: {outputPath}");
        Console.WriteLine();

        ReplaceSumIfWithSumIfs(inputPath, outputPath);
    }
}