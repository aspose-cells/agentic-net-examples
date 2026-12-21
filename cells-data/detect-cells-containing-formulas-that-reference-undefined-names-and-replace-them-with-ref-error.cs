// Title: Detect Excel formulas that reference undefined named ranges and replace them with #REF! error using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells find formulas with undefined named ranges | replace missing name references with #REF! in an Excel workbook using Aspose.Cells | scan all cells for undefined names and update formulas in .NET | how to validate named ranges in Excel with Aspose.Cells C# | regex based detection of unknown identifiers in Excel formulas using Aspose.Cells | convert formulas referencing non‑existent names to #REF! error programmatically
// Tags: undefined named range detection Aspose.Cells | replace formula with #REF error C# | Excel formula token parsing Aspose.Cells | named range validation workbook Aspose.Cells | regex based formula analysis C# | scan cells for missing names Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

// The example loads an Excel workbook with Aspose.Cells, builds a set of defined names, iterates through every cell, and uses a regular expression to extract tokens from each formula while ignoring built‑in functions and cell references. If a token is not a defined name, the formula is replaced with the string "#REF!". The modified workbook is then saved to the specified output file.
class Program
{
    // Simple list of common Excel functions to ignore when scanning formula tokens.
    private static readonly HashSet<string> ExcelFunctions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
    {
        "SUM","AVERAGE","COUNT","MAX","MIN","IF","AND","OR","NOT","VLOOKUP","HLOOKUP",
        "INDEX","MATCH","LEFT","RIGHT","MID","LEN","TRIM","CONCATENATE","ROUND",
        "ROUNDUP","ROUNDDOWN","ABS","POWER","SQRT","DATE","TIME","NOW","TODAY",
        "OFFSET","INDIRECT","CHOOSE","ISERROR","ISNA","IFERROR","IFNA"
    };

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

            // Build a set of defined name identifiers present in the workbook
            HashSet<string> definedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (Name name in workbook.Worksheets.Names)
            {
                definedNames.Add(name.Text);
            }

            // Iterate through all worksheets and cells
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        try
                        {
                            Cell cell = cells[row, col];
                            if (cell == null) continue;

                            // Process only formula cells
                            if (!string.IsNullOrEmpty(cell.Formula))
                            {
                                if (ReferencesUndefinedName(cell.Formula, definedNames))
                                {
                                    // Replace the formula with a #REF! error (as a string value)
                                    cell.PutValue("#REF!");
                                    Console.WriteLine($"Replaced undefined name in cell {cell.Name} on sheet \"{sheet.Name}\".");
                                }
                            }
                        }
                        catch (Exception cellEx)
                        {
                            Console.WriteLine($"Cell processing error at {sheet.Name}!{row},{col}: {cellEx.Message}");
                        }
                    }
                }
            }

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Processing complete. Modified workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An exception occurred: {ex.Message}");
        }
    }

    /// <param name="formula">The formula string (e.g., \"=MyName1+SUM(A1:A5)\").</param>
    /// <param name="definedNames">Set of defined name identifiers present in the workbook.</param>
    /// <returns>True if an undefined name is referenced; otherwise false.</returns>
    private static bool ReferencesUndefinedName(string formula, HashSet<string> definedNames)
    {
        // Remove leading '=' if present
        string trimmed = formula.StartsWith("=") ? formula.Substring(1) : formula;

        // Regex to capture potential name tokens (identifiers)
        var tokenRegex = new Regex(@"\b([A-Za-z_][A-Za-z0-9_]*)\b", RegexOptions.Compiled);
        var matches = tokenRegex.Matches(trimmed);

        foreach (Match match in matches)
        {
            string token = match.Groups[1].Value;

            // Skip known Excel functions
            if (ExcelFunctions.Contains(token))
                continue;

            // Skip cell references (e.g., A1, $B$2)
            if (IsCellReference(token))
                continue;

            // If token is not a defined name, it is undefined
            if (!definedNames.Contains(token))
                return true;
        }

        return false;
    }

    private static bool IsCellReference(string token)
    {
        // Pattern: optional $ + letters (1-3) + optional $ + digits (1+)
        var cellRefRegex = new Regex(@"^\$?[A-Za-z]{1,3}\$?\d+$", RegexOptions.Compiled);
        return cellRefRegex.IsMatch(token);
    }
}
