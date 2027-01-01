using System;
using System.Collections.Generic;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

class Program
{
    // Name of the placeholder sheet that will replace missing references
    private const string PlaceholderSheetName = "Placeholder";

    static void Main(string[] args)
    {
        // Validate arguments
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

            // Ensure placeholder sheet exists
            EnsurePlaceholderSheet(workbook);

            // Cache current sheet names for quick lookup
            HashSet<string> existingSheetNames = GetExistingSheetNames(workbook);

            // Regular expression to find sheet references in formulas.
            // It matches patterns like Sheet1!A1, 'My Sheet'!B2, etc.
            // Group 1 captures the whole sheet reference (including quotes if present)
            // Group 2 captures the sheet name without surrounding quotes
            Regex sheetRefRegex = new Regex(@"(?:(?:'([^']+)')|([^'!]+))!", RegexOptions.Compiled);

            // Iterate through all worksheets and cells
            foreach (Worksheet ws in workbook.Worksheets)
            {
                Cells cells = ws.Cells;
                // Iterate only over cells that contain formulas
                foreach (Cell cell in cells)
                {
                    if (!cell.IsFormula) continue;

                    string originalFormula = cell.Formula;
                    string updatedFormula = originalFormula;
                    bool formulaChanged = false;

                    // Find all sheet references in the formula
                    MatchCollection matches = sheetRefRegex.Matches(originalFormula);
                    foreach (Match match in matches)
                    {
                        // Determine the sheet name captured
                        string sheetName = match.Groups[1].Success ? match.Groups[1].Value : match.Groups[2].Value;

                        // If the sheet does not exist, replace it with the placeholder
                        if (!existingSheetNames.Contains(sheetName))
                        {
                            // Build the replacement (quote if name contains spaces or special chars)
                            string replacement = NeedsQuoting(PlaceholderSheetName) ? $"'{PlaceholderSheetName}'!" : $"{PlaceholderSheetName}!";

                            // Replace only the specific occurrence (use the match's index and length)
                            int startIdx = match.Index;
                            int length = match.Length;
                            updatedFormula = updatedFormula.Remove(startIdx, length).Insert(startIdx, replacement);
                            formulaChanged = true;

                            // Update the cache of existing sheet names to include placeholder (already ensured)
                        }
                    }

                    if (formulaChanged)
                    {
                        cell.Formula = updatedFormula;
                        Console.WriteLine($"Updated formula in {ws.Name}!{cell.Name}:");
                        Console.WriteLine($"  Old: {originalFormula}");
                        Console.WriteLine($"  New: {updatedFormula}");
                    }
                }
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

    // Ensures that a worksheet named PlaceholderSheetName exists; creates it if missing.
    private static void EnsurePlaceholderSheet(Workbook workbook)
    {
        foreach (Worksheet ws in workbook.Worksheets)
        {
            if (ws.Name.Equals(PlaceholderSheetName, StringComparison.OrdinalIgnoreCase))
                return; // Already present
        }

        // Add at the end
        Worksheet placeholder = workbook.Worksheets.Add(PlaceholderSheetName);
        // Optionally put a note in A1
        placeholder.Cells["A1"].PutValue($"This sheet is a placeholder for missing references.");
        Console.WriteLine($"Placeholder sheet \"{PlaceholderSheetName}\" created.");
    }

    // Returns a set of all worksheet names in the workbook.
    private static HashSet<string> GetExistingSheetNames(Workbook workbook)
    {
        HashSet<string> names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (Worksheet ws in workbook.Worksheets)
        {
            names.Add(ws.Name);
        }
        return names;
    }

    // Determines if a sheet name needs to be quoted in a formula.
    private static bool NeedsQuoting(string sheetName)
    {
        // Quote if the name contains spaces, single quotes, or any character other than letters, digits, or underscore
        return Regex.IsMatch(sheetName, @"[\s'!@#$%^&*()+={}\[\]|\\;:,<>/?`~]");
    }
}