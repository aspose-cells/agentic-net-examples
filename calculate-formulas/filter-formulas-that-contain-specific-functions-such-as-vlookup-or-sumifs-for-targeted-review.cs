using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using System.Drawing;

namespace FormulaFilterDemo
{
    class Program
    {
        // List of function names to search for (case‑insensitive)
        private static readonly string[] TargetFunctions = new[] { "VLOOKUP", "SUMIFS" };

        static void Main(string[] args)
        {
            try
            {
                // Validate input arguments
                if (args.Length < 1)
                {
                    Console.WriteLine("Usage: FormulaFilterDemo <input‑excel‑file> [output‑excel‑file]");
                    return;
                }

                string inputPath = args[0];
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Determine output path
                string outputPath = args.Length >= 2 ? args[1] : Path.Combine(
                    Path.GetDirectoryName(inputPath) ?? Environment.CurrentDirectory,
                    Path.GetFileNameWithoutExtension(inputPath) + "_Filtered" + Path.GetExtension(inputPath));

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook \"{inputPath}\". Worksheets count: {workbook.Worksheets.Count}");

                // Store found formulas for reporting
                List<(string SheetName, string CellName, string Formula)> matches = new List<(string, string, string)>();

                // Iterate through all worksheets and cells
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;
                    // Use the cell iterator for efficiency
                    foreach (Cell cell in cells)
                    {
                        // Only consider cells that actually contain a formula
                        if (cell.IsFormula && !string.IsNullOrEmpty(cell.Formula))
                        {
                            string formulaUpper = cell.Formula.ToUpperInvariant();
                            foreach (string func in TargetFunctions)
                            {
                                if (formulaUpper.Contains(func))
                                {
                                    matches.Add((sheet.Name, cell.Name, cell.Formula));
                                    // Highlight the cell for visual review (light yellow background)
                                    Style style = cell.GetStyle();
                                    style.ForegroundColor = Color.LightYellow;
                                    style.Pattern = BackgroundType.Solid;
                                    cell.SetStyle(style);
                                    break; // No need to check other functions for this cell
                                }
                            }
                        }
                    }
                }

                // Report results
                Console.WriteLine();
                Console.WriteLine("=== Formula Filter Results ===");
                if (matches.Count == 0)
                {
                    Console.WriteLine("No formulas containing the specified functions were found.");
                }
                else
                {
                    Console.WriteLine($"Found {matches.Count} matching formula(s):");
                    foreach (var (sheetName, cellName, formula) in matches)
                    {
                        Console.WriteLine($"Sheet: \"{sheetName}\", Cell: {cellName}, Formula: {formula}");
                    }
                }

                // Save the workbook with highlighted cells
                workbook.Save(outputPath);
                Console.WriteLine();
                Console.WriteLine($"Workbook with highlighted cells saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unhandled exception: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}