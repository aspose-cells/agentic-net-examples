using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using Aspose.Cells;

class Program
{
    // List of common English (US) function names supported by Aspose.Cells.
    // This list can be extended as needed.
    private static readonly HashSet<string> EnglishFunctions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
    {
        "SUM", "AVERAGE", "COUNT", "MAX", "MIN", "IF", "AND", "OR", "NOT",
        "VLOOKUP", "HLOOKUP", "INDEX", "MATCH", "ROUND", "ROUNDUP", "ROUNDDOWN",
        "LEN", "LEFT", "RIGHT", "MID", "TRIM", "CONCATENATE", "SUBTOTAL"
    };

    static void Main(string[] args)
    {
        try
        {
            // Create a new workbook and access the first worksheet.
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Populate some sample data.
            cells["A1"].PutValue(10);
            cells["A2"].PutValue(20);
            cells["A3"].PutValue(30);
            cells["B1"].PutValue(5);

            // Assign a formula using English function names and commas.
            string formulaToTest = "=SUM(A1:A3, B1)";
            cells["C1"].Formula = formulaToTest;

            // Verify the formula.
            bool isValid = VerifyFormula(cells["C1"]);

            if (isValid)
            {
                Console.WriteLine("Formula verification succeeded for cell C1: \"" + cells["C1"].Formula + "\"");
            }
            else
            {
                Console.WriteLine("Formula verification FAILED for cell C1: \"" + cells["C1"].Formula + "\"");
            }

            // Demonstrate a failing case (semicolon separator and a localized function name).
            string badFormula = "=SUMME(A1;A2)"; // German "SUMME" and semicolon.
            cells["D1"].Formula = badFormula;

            bool isBadValid = VerifyFormula(cells["D1"]);
            if (isBadValid)
            {
                Console.WriteLine("Unexpected success: formula \"" + cells["D1"].Formula + "\" passed verification.");
            }
            else
            {
                Console.WriteLine("Correctly identified invalid formula in D1: \"" + cells["D1"].Formula + "\"");
            }

            // Calculate formulas (optional, ensures values are up‑to‑date).
            workbook.CalculateFormula();

            // Save the workbook for visual inspection (optional).
            workbook.Save("FormulaVerificationDemo.xlsx", SaveFormat.Xlsx);
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }

    /// <summary>
    /// Verifies that a cell's formula uses English (US) function names and commas as argument separators.
    /// </summary>
    /// <param name="cell">The cell containing the formula to verify.</param>
    /// <returns>True if the formula conforms to the requirements; otherwise false.</returns>
    private static bool VerifyFormula(Cell cell)
    {
        // Retrieve the formula as stored (English representation).
        string formula = cell.Formula;

        if (string.IsNullOrEmpty(formula))
        {
            Console.WriteLine("Cell does not contain a formula.");
            return false;
        }

        // Ensure the formula starts with '='.
        if (!formula.StartsWith("="))
        {
            Console.WriteLine("Formula does not start with '='.");
            return false;
        }

        // Check for prohibited argument separator ';' (semicolon).
        if (formula.Contains(";"))
        {
            Console.WriteLine("Formula contains semicolon ';' as an argument separator.");
            return false;
        }

        // Use regex to extract function names (e.g., SUM, IF) before '('.
        // Pattern explanation:
        //   (?<![A-Za-z0-9_])   - ensures we are not preceded by a word character
        //   ([A-Za-z]+)         - captures the function name
        //   \s*\(                - followed by optional spaces and an opening parenthesis
        Regex funcRegex = new Regex(@"(?<![A-Za-z0-9_])([A-Za-z]+)\s*\(", RegexOptions.Compiled);
        MatchCollection matches = funcRegex.Matches(formula);

        foreach (Match match in matches)
        {
            string funcName = match.Groups[1].Value;
            if (!EnglishFunctions.Contains(funcName))
            {
                Console.WriteLine("Detected non‑English or unsupported function name: \"" + funcName + "\".");
                return false;
            }
        }

        // If we reach this point, the formula passed all checks.
        return true;
    }
}