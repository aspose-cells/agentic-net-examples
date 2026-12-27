using System;
using System.IO;
using Aspose.Cells;

class Program
{
    /// <summary>
    /// Entry point of the program.
    /// Expects two command‑line arguments:
    /// 1. Path to the source Excel file.
    /// 2. Path where the modified Excel file will be saved.
    /// </summary>
    static void Main(string[] args)
    {
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <input.xlsx> <output.xlsx>");
            return;
        }

        string inputPath = args[0];
        string outputPath = args[1];

        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Replace VLOOKUP formulas with INDEX‑MATCH equivalents
            ReplaceVlookupWithIndexMatch(workbook);

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Successfully saved the updated workbook to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }

    /// <summary>
    /// Scans all worksheets and cells in the given workbook, finds formulas that start with VLOOKUP,
    /// and replaces them with an equivalent INDEX‑MATCH formula.
    /// </summary>
    /// <param name="workbook">The workbook to process.</param>
    private static void ReplaceVlookupWithIndexMatch(Workbook workbook)
    {
        foreach (Worksheet sheet in workbook.Worksheets)
        {
            // Determine the used range to avoid iterating over the entire sheet
            int maxRow = sheet.Cells.MaxDataRow;
            int maxCol = sheet.Cells.MaxDataColumn;

            for (int row = 0; row <= maxRow; row++)
            {
                for (int col = 0; col <= maxCol; col++)
                {
                    Cell cell = sheet.Cells[row, col];
                    if (cell == null || string.IsNullOrEmpty(cell.Formula))
                        continue;

                    string formula = cell.Formula.Trim();

                    // Check for VLOOKUP (case‑insensitive) at the start of the formula
                    if (formula.StartsWith("=VLOOKUP", StringComparison.OrdinalIgnoreCase))
                    {
                        string newFormula = ConvertVlookupToIndexMatch(formula);
                        if (!string.IsNullOrEmpty(newFormula))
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
    }

    /// <summary>
    /// Converts a VLOOKUP formula string to an INDEX‑MATCH formula string.
    /// Supports the standard four‑argument VLOOKUP syntax.
    /// If the formula cannot be parsed, returns null.
    /// </summary>
    /// <param name="vlookupFormula">The original VLOOKUP formula (including leading '=')</param>
    /// <returns>Equivalent INDEX‑MATCH formula or null if conversion fails.</returns>
    private static string ConvertVlookupToIndexMatch(string vlookupFormula)
    {
        // Remove the leading '=' and the function name
        // Expected format: =VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])
        int startParen = vlookupFormula.IndexOf('(');
        int endParen = vlookupFormula.LastIndexOf(')');
        if (startParen < 0 || endParen < 0 || endParen <= startParen)
            return null; // malformed

        string argsContent = vlookupFormula.Substring(startParen + 1, endParen - startParen - 1);
        // Split arguments by commas – VLOOKUP arguments never contain commas themselves
        string[] args = argsContent.Split(new char[] { ',' }, StringSplitOptions.RemoveEmptyEntries);
        if (args.Length < 3 || args.Length > 4)
            return null; // unsupported number of arguments

        // Trim whitespace from each argument
        for (int i = 0; i < args.Length; i++)
            args[i] = args[i].Trim();

        string lookupValue = args[0];
        string tableArray = args[1];
        string colIndexNum = args[2];
        string rangeLookup = args.Length == 4 ? args[3] : "FALSE";

        // Determine match_type for MATCH based on range_lookup
        // FALSE (exact) -> 0, TRUE (approx) -> 1
        string matchType = (rangeLookup.Equals("TRUE", StringComparison.OrdinalIgnoreCase) ||
                            rangeLookup.Equals("1")) ? "1" : "0";

        // Build INDEX‑MATCH formula:
        // =INDEX(tableArray, MATCH(lookupValue, INDEX(tableArray,0,1), matchType), colIndexNum)
        string indexMatchFormula = $"=INDEX({tableArray}, MATCH({lookupValue}, INDEX({tableArray},0,1), {matchType}), {colIndexNum})";

        return indexMatchFormula;
    }
}