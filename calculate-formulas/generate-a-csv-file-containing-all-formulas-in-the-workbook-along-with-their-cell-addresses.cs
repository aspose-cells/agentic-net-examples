// Title: Generate a CSV file listing every formula and its cell address from an Excel workbook using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells extract all formulas with cell references to CSV | How to list worksheet formulas and their addresses in a CSV using Aspose.Cells | Export Excel formulas and their locations to a CSV file in .NET | Aspose.Cells iterate used cells and write formulas to CSV | Command‑line tool to save formulas from .xlsx to CSV with Aspose.Cells
// Tags: Aspose.Cells generate formula list CSV | C# enumerate used cells for formulas | output sheet!A1 formula pair Aspose.Cells | CLI utility export Excel formulas .NET | UTF‑8 CSV writer for Excel formulas

using System;
using System.IO;
using Aspose.Cells;

namespace ExtractFormulasToCsv
{
    // A C# console program that accepts a workbook path and an output CSV path, loads the workbook with Aspose.Cells, iterates all worksheets and used cells, captures cells with a non‑empty Formula property, builds a full address (SheetName!A1), escapes quotes, and writes each address‑formula pair to a UTF‑8 CSV file with a header line.
    class Program
    {
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length != 2)
                {
                    Console.WriteLine("Usage: ExtractFormulasToCsv <sourceWorkbookPath> <outputCsvPath>");
                    return;
                }

                string sourcePath = args[0];
                string outputCsvPath = args[1];

                if (!File.Exists(sourcePath))
                {
                    Console.WriteLine($"Error: The source workbook file \"{sourcePath}\" does not exist.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(sourcePath);

                // Prepare to write CSV
                using (StreamWriter writer = new StreamWriter(outputCsvPath, false, System.Text.Encoding.UTF8))
                {
                    // Write CSV header
                    writer.WriteLine("CellAddress,Formula");

                    // Iterate through all worksheets
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        Cells cells = sheet.Cells;

                        // Iterate through all used cells in the worksheet
                        foreach (Cell cell in cells)
                        {
                            // A cell contains a formula if its Formula property is not null/empty
                            if (!string.IsNullOrEmpty(cell.Formula))
                            {
                                // Build full address: SheetName!A1
                                string address = $"{sheet.Name}!{cell.Name}";

                                // Escape double quotes in the formula for CSV compliance
                                string escapedFormula = cell.Formula.Replace("\"", "\"\"");

                                // Enclose the formula in double quotes (required if it contains commas or quotes)
                                writer.WriteLine($"{address},\"{escapedFormula}\"");
                            }
                        }
                    }
                }

                Console.WriteLine($"Successfully extracted formulas to \"{outputCsvPath}\".");
            }
            catch (Exception ex)
            {
                // Output full exception details – do not hide failures
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}
