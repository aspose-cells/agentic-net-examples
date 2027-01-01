// Title: Automatically prepend missing '=' to Excel formulas in a workbook using Aspose.Cells for .NET
// Common Searches: C# program to add leading equal sign to formulas stored as text in an .xlsx with Aspose.Cells | how to detect and fix string formulas without '=' in an Excel file using Aspose.Cells .NET | batch correct malformed Excel formulas across all worksheets with Aspose.Cells library | Aspose.Cells C# scan workbook for formulas missing equal sign and recalculate after fixing | command‑line tool to repair Excel formulas that lack the leading '=' using Aspose.Cells
// Tags: prepend missing equal sign to cell formulas Aspose.Cells | detect string formulas without leading equals Aspose.Cells | batch fix Excel formulas .NET | recalculate workbook after formula correction Aspose.Cells | command line Excel formula fixer C#

using System;
using System.IO;
using Aspose.Cells;

namespace FormulaFixer
{
    // A C# console utility that loads an Excel workbook with Aspose.Cells, iterates through every worksheet and used cell range, identifies string cells that look like formulas but lack a leading '=', prefixes them with '=', assigns the corrected value to the cell's Formula property, recalculates all formulas, and saves the updated file. The tool reports the number of formulas fixed and supports optional output file naming.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Error: No input file specified.");
                Console.WriteLine("Usage: FormulaFixer.exe <input.xlsx> [output.xlsx]");
                return;
            }

            string inputPath = args[0];
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            string outputPath = args.Length > 1 ? args[1] : inputPath;

            try
            {
                // Load the workbook inside a using block for proper disposal
                using (Workbook workbook = new Workbook(inputPath))
                {
                    int totalFixed = 0;

                    // Iterate through all worksheets
                    foreach (Worksheet worksheet in workbook.Worksheets)
                    {
                        Cells cells = worksheet.Cells;

                        // Determine the used range
                        int maxRow = cells.MaxDataRow;
                        int maxCol = cells.MaxDataColumn;

                        // Scan each cell in the used range
                        for (int row = 0; row <= maxRow; row++)
                        {
                            for (int col = 0; col <= maxCol; col++)
                            {
                                Cell cell = cells[row, col];

                                // Process only cells that contain a string value
                                if (cell.Type == CellValueType.IsString)
                                {
                                    string raw = cell.StringValue?.Trim();

                                    if (string.IsNullOrEmpty(raw))
                                        continue;

                                    // Skip if it already starts with '='
                                    if (raw.StartsWith("="))
                                        continue;

                                    // Heuristic: treat as a formula if it contains '(' and ')' and has a letter before '('
                                    int openParenIndex = raw.IndexOf('(');
                                    int closeParenIndex = raw.IndexOf(')');

                                    if (openParenIndex > 0 && closeParenIndex > openParenIndex)
                                    {
                                        string beforeParen = raw.Substring(0, openParenIndex);
                                        if (ContainsLetter(beforeParen))
                                        {
                                            // Prefix with '=' and assign as a formula
                                            cell.Formula = "=" + raw;
                                            totalFixed++;
                                            Console.WriteLine($"Fixed formula at {worksheet.Name}!{cell.Name}: \"{raw}\" -> \"={raw}\"");
                                        }
                                    }
                                }
                            }
                        }
                    }

                    // Recalculate all formulas after fixing
                    workbook.CalculateFormula();

                    // Save the workbook
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Processing complete. Fixed {totalFixed} formula(s). Workbook saved to \"{outputPath}\".");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static bool ContainsLetter(string text)
        {
            foreach (char ch in text)
            {
                if (char.IsLetter(ch))
                    return true;
            }
            return false;
        }
    }
}
