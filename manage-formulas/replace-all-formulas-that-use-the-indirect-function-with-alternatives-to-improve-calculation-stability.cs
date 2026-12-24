using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

class Program
{
    /// <summary>
    /// Entry point. Expects two arguments:
    /// 1. Input Excel file path (required)
    /// 2. Output Excel file path (optional, defaults to "output.xlsx")
    /// </summary>
    static void Main(string[] args)
    {
        if (args.Length == 0)
        {
            Console.WriteLine("Usage: Program.exe <input.xlsx> [output.xlsx]");
            return;
        }

        string inputPath = args[0];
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
            Console.WriteLine($"Loaded workbook \"{inputPath}\" with {workbook.Worksheets.Count} worksheet(s).");

            // Regular expression to locate INDIRECT calls (case‑insensitive)
            // Captures the argument inside the parentheses.
            Regex indirectRegex = new Regex(@"INDIRECT\s*\(\s*(?<arg>[^)]+)\s*\)", RegexOptions.IgnoreCase);

            int totalReplacements = 0;

            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;
                // Iterate over all cells that contain formulas
                foreach (Cell cell in cells)
                {
                    if (string.IsNullOrEmpty(cell.Formula))
                        continue;

                    string originalFormula = cell.Formula;
                    if (!originalFormula.Contains("INDIRECT", StringComparison.OrdinalIgnoreCase))
                        continue;

                    string newFormula = originalFormula;
                    bool formulaChanged = false;

                    // Find all INDIRECT occurrences in the formula
                    MatchCollection matches = indirectRegex.Matches(originalFormula);
                    foreach (Match match in matches)
                    {
                        string argText = match.Groups["arg"].Value.Trim();

                        // Determine the address that INDIRECT resolves to
                        string resolvedAddress = ResolveIndirectArgument(argText, sheet, cells);

                        if (string.IsNullOrEmpty(resolvedAddress))
                        {
                            Console.WriteLine($"Warning: Could not resolve INDIRECT argument \"{argText}\" in cell {cell.Name} on sheet \"{sheet.Name}\". Leaving original formula.");
                            continue;
                        }

                        // Build replacement string (e.g., replace INDIRECT("A1") with A1)
                        // If the resolved address contains spaces or special characters, wrap it in single quotes.
                        string replacement = resolvedAddress.Contains(" ") ? $"'{resolvedAddress}'" : resolvedAddress;

                        // Replace only the current match (use index/length to avoid affecting other matches)
                        int start = match.Index;
                        int length = match.Length;
                        newFormula = newFormula.Remove(start, length).Insert(start, replacement);

                        // Since we modified the formula, break to re‑evaluate matches on the new formula
                        formulaChanged = true;
                        break;
                    }

                    if (formulaChanged && newFormula != originalFormula)
                    {
                        Console.WriteLine($"Replacing formula in {sheet.Name}!{cell.Name}:");
                        Console.WriteLine($"  Old: {originalFormula}");
                        Console.WriteLine($"  New: {newFormula}");
                        cell.Formula = newFormula;
                        totalReplacements++;
                    }
                }
            }

            // Recalculate all formulas after replacements
            try
            {
                workbook.CalculateFormula(new CalculationOptions());
            }
            catch (Exception calcEx)
            {
                Console.WriteLine($"Warning: Formula recalculation failed – {calcEx.Message}");
            }

            // Save the modified workbook
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Processing complete. {totalReplacements} formula(s) updated.");
                Console.WriteLine($"Saved modified workbook to \"{outputPath}\".");
            }
            catch (Exception saveEx)
            {
                Console.WriteLine($"Error saving workbook: {saveEx.Message}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error processing workbook: {ex.Message}");
        }
    }

    /// <summary>
    /// Resolves the argument passed to INDIRECT and returns a cell address string.
    /// Handles three common patterns:
    /// 1. Quoted literal address, e.g. "A1" or "Sheet1!B2"
    /// 2. Reference to another cell that contains the address as text, e.g. A1
    /// 3. Simple concatenations using & (e.g., "A"&B1) – evaluated via Aspose.Cells calculation engine.
    /// Returns null if the address cannot be determined.
    /// </summary>
    private static string ResolveIndirectArgument(string arg, Worksheet currentSheet, Cells currentCells)
    {
        // Trim surrounding whitespace
        arg = arg.Trim();

        // Case 1: Argument is a quoted string literal
        if ((arg.StartsWith("\"") && arg.EndsWith("\"")) || (arg.StartsWith("'") && arg.EndsWith("'")))
        {
            // Remove the surrounding quotes
            return arg.Substring(1, arg.Length - 2);
        }

        // Case 2: Argument is a direct cell reference (e.g., A1 or Sheet1!A1)
        try
        {
            if (arg.Contains("!"))
            {
                // Split sheet name and cell reference
                string[] parts = arg.Split('!');
                string sheetName = parts[0].Trim('\'');
                string cellRef = parts[1];

                Worksheet targetSheet = currentSheet.Workbook.Worksheets[sheetName];
                if (targetSheet != null)
                {
                    Cell refCell = targetSheet.Cells[cellRef];
                    if (refCell != null && refCell.Type == CellValueType.IsString)
                        return refCell.StringValue;
                }
            }
            else
            {
                Cell refCell = currentCells[arg];
                if (refCell != null && refCell.Type == CellValueType.IsString)
                    return refCell.StringValue;
            }
        }
        catch
        {
            // Ignored – fall through to next case
        }

        // Case 3: Complex expression (e.g., "A"&B1). Evaluate using the worksheet calculation engine.
        try
        {
            string expr = arg.StartsWith("=") ? arg.Substring(1) : arg;
            string formula = "=" + expr;
            object result = currentSheet.CalculateFormula(formula, new CalculationOptions());
            return result?.ToString();
        }
        catch
        {
            // If evaluation fails, return null.
            return null;
        }
    }
}