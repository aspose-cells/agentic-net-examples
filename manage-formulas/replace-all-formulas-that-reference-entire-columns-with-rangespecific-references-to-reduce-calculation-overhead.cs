using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

class Program
{
    // Regular expression to find whole‑column references like A:A, $B:$B, C:D etc.
    // We will only replace references where the start and end column are the same.
    private static readonly Regex WholeColumnRegex = new Regex(
        @"(\$?[A-Z]+):(\$?[A-Z]+)",
        RegexOptions.Compiled | RegexOptions.IgnoreCase);

    static void Main(string[] args)
    {
        // -----------------------------------------------------------------
        // Input / output handling
        // -----------------------------------------------------------------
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

        // -----------------------------------------------------------------
        // Load the workbook
        // -----------------------------------------------------------------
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

        // -----------------------------------------------------------------
        // Process each worksheet
        // -----------------------------------------------------------------
        foreach (Worksheet sheet in workbook.Worksheets)
        {
            // Determine the last used row in the sheet.
            // If the sheet is empty MaxDataRow returns -1.
            int lastUsedRowZeroBased = sheet.Cells.MaxDataRow;
            int lastRowNumber = lastUsedRowZeroBased >= 0
                ? lastUsedRowZeroBased + 1               // convert to 1‑based Excel row number
                : 1048576;                                 // Excel's maximum rows

            // Iterate over all cells that contain formulas.
            foreach (Cell cell in sheet.Cells)
            {
                if (!cell.IsFormula) continue;

                string originalFormula = cell.Formula;
                string updatedFormula = ReplaceWholeColumnReferences(originalFormula, lastRowNumber);

                if (!originalFormula.Equals(updatedFormula, StringComparison.Ordinal))
                {
                    cell.Formula = updatedFormula;
                    Console.WriteLine($"Updated formula in {sheet.Name}!{cell.Name}: \"{originalFormula}\" => \"{updatedFormula}\"");
                }
            }
        }

        // -----------------------------------------------------------------
        // Re‑calculate formulas (optional but often desired)
        // -----------------------------------------------------------------
        try
        {
            workbook.CalculateFormula();
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Formula calculation failed: {ex.Message}");
        }

        // -----------------------------------------------------------------
        // Save the modified workbook
        // -----------------------------------------------------------------
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\"");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }

    /// <summary>
    /// Replaces whole‑column references (e.g., A:A) in a formula with a
    /// range that spans from row 1 to the supplied <paramref name="lastRow"/>.
    /// </summary>
    /// <param name="formula">The original formula string.</param>
    /// <param name="lastRow">The last row number (1‑based) to use in the replacement range.</param>
    /// <returns>The formula with column references replaced where applicable.</returns>
    private static string ReplaceWholeColumnReferences(string formula, int lastRow)
    {
        // Use Regex.Replace with a MatchEvaluator so we can decide per match.
        return WholeColumnRegex.Replace(formula, match =>
        {
            // Extract column parts, stripping any leading '$' characters.
            string colStart = match.Groups[1].Value.Replace("$", "").ToUpperInvariant();
            string colEnd   = match.Groups[2].Value.Replace("$", "").ToUpperInvariant();

            // Only replace when the reference is a single whole column (A:A, $B:$B, etc.).
            if (colStart != colEnd)
                return match.Value; // leave unchanged (e.g., A:B is a multi‑column range)

            // Convert column name to index and back to ensure proper formatting (handles AA, AB, …).
            int colIndex = CellsHelper.ColumnNameToIndex(colStart);
            string colLetter = CellsHelper.ColumnIndexToName(colIndex);

            // Preserve any absolute ($) prefix that existed in the original reference.
            string prefix = match.Groups[1].Value.StartsWith("$") ? "$" : "";

            // Build the new range string, e.g., $A$1:$A$1048576 or A1:A1048576.
            string startCell = $"{prefix}{colLetter}1";
            string endCell   = $"{prefix}{colLetter}{lastRow}";
            return $"{startCell}:{endCell}";
        });
    }
}