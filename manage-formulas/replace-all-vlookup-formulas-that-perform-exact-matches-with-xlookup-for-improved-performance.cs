using System;
using System.IO;
using System.Collections.Generic;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Validate input arguments
        if (args.Length < 1)
        {
            Console.WriteLine("Usage: Program.exe <input.xlsx> [output.xlsx]");
            return;
        }

        string inputPath = args[0];
        string outputPath = args.Length > 1
            ? args[1]
            : Path.Combine(
                Path.GetDirectoryName(inputPath) ?? Directory.GetCurrentDirectory(),
                Path.GetFileNameWithoutExtension(inputPath) + "_xlookup.xlsx");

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
                    if (cell.IsFormula)
                    {
                        string originalFormula = cell.Formula;
                        string newFormula = ConvertVlookupToXlookup(originalFormula);
                        if (!string.IsNullOrEmpty(newFormula) && newFormula != originalFormula)
                        {
                            Console.WriteLine($"Replacing formula in {sheet.Name}!{cell.Name}:");
                            Console.WriteLine($"  Old: {originalFormula}");
                            Console.WriteLine($"  New: {newFormula}");
                            cell.Formula = newFormula;
                        }
                    }
                }
            }

            // Recalculate formulas after replacement
            // (Disabling the calculation chain is optional; omitted for compatibility)
            workbook.CalculateFormula();

            // Ensure output directory exists
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }

    /// <summary>
    /// Converts a VLOOKUP formula that performs an exact match (range_lookup = FALSE or 0)
    /// into an equivalent XLOOKUP formula.
    /// Returns the original formula if it cannot be converted.
    /// </summary>
    static string ConvertVlookupToXlookup(string formula)
    {
        if (string.IsNullOrWhiteSpace(formula))
            return formula;

        // Trim leading '=' if present
        string trimmed = formula.TrimStart('=').Trim();

        // Quick check for VLOOKUP (case‑insensitive)
        if (!trimmed.StartsWith("VLOOKUP", StringComparison.OrdinalIgnoreCase))
            return formula;

        // Extract the argument list inside the parentheses
        int openParen = trimmed.IndexOf('(');
        int closeParen = trimmed.LastIndexOf(')');
        if (openParen < 0 || closeParen < 0 || closeParen <= openParen)
            return formula; // malformed

        string argsContent = trimmed.Substring(openParen + 1, closeParen - openParen - 1);

        // Split arguments by commas (does not handle commas inside quoted strings or nested functions)
        string[] parts = SplitFormulaArguments(argsContent);
        if (parts.Length < 3)
            return formula; // not enough arguments

        // Determine if the fourth argument (range_lookup) exists and indicates exact match
        bool isExactMatch = false;
        if (parts.Length >= 4)
        {
            string rangeLookup = parts[3].Trim();
            if (rangeLookup.Equals("FALSE", StringComparison.OrdinalIgnoreCase) ||
                rangeLookup.Equals("0"))
            {
                isExactMatch = true;
            }
        }
        else
        {
            // If the fourth argument is omitted, VLOOKUP defaults to approximate match,
            // so we do NOT replace it.
            return formula;
        }

        if (!isExactMatch)
            return formula; // only replace exact‑match VLOOKUP

        // Build XLOOKUP formula:
        // =XLOOKUP(lookup_value, INDEX(table_array,0,1), INDEX(table_array,0,col_index_num), "",0)
        string lookupValue = parts[0].Trim();
        string tableArray = parts[1].Trim();
        string colIndexNum = parts[2].Trim();

        string xlookup = $"=XLOOKUP({lookupValue},INDEX({tableArray},0,1),INDEX({tableArray},0,{colIndexNum}),\"\",0)";
        return xlookup;
    }

    /// <summary>
    /// Splits a function argument string by commas while respecting parentheses.
    /// This simple parser handles nested functions but not commas inside quoted strings.
    /// </summary>
    static string[] SplitFormulaArguments(string args)
    {
        var result = new List<string>();
        int start = 0;
        int depth = 0;
        for (int i = 0; i < args.Length; i++)
        {
            char c = args[i];
            if (c == '(')
                depth++;
            else if (c == ')')
                depth--;
            else if (c == ',' && depth == 0)
            {
                result.Add(args.Substring(start, i - start));
                start = i + 1;
            }
        }
        // Add the final segment
        result.Add(args.Substring(start));
        return result.ToArray();
    }
}