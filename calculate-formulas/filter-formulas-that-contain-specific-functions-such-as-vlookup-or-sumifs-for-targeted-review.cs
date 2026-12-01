// Title: C# example: filter Excel formulas containing VLOOKUP or SUMIFS with Aspose.Cells
// Common Searches: Aspose.Cells C# find cells that use VLOOKUP formula | How to extract SUMIFS formulas from an Excel workbook using Aspose.Cells .NET | Save matched formulas to a new worksheet with Aspose.Cells in C# | List all formulas containing specific functions across all sheets using Aspose.Cells | Command‑line tool to filter Excel formulas by function name in C#
// Tags: filter formulas by function Aspose.Cells | extract VLOOKUP formulas C# | extract SUMIFS formulas C# | write filtered formulas to new worksheet Aspose.Cells | scan workbook for specific functions Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace FormulaFilterApp
{
    // Loads an Excel workbook with Aspose.Cells, iterates every used cell on all worksheets, detects formulas that include VLOOKUP or SUMIFS, collects sheet name, cell address, and formula text, prints a summary, and optionally writes the matches to a new "FilteredFormulas" worksheet and saves the file.
    class Program
    {
        static void Main(string[] args)
        {
            if (args == null || args.Length == 0)
            {
                Console.WriteLine("Usage: FormulaFilterApp <inputFilePath> [outputFilePath]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1 ? args[1] : null;

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                using (Workbook workbook = new Workbook(inputPath))
                {
                    // List to hold matched formulas
                    List<FormulaInfo> matchedFormulas = new List<FormulaInfo>();

                    // Functions to look for
                    string[] targetFunctions = new[] { "VLOOKUP", "SUMIFS" };

                    // Scan all worksheets
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        Cells cells = sheet.Cells;

                        // Scan used cells only
                        foreach (Cell cell in cells)
                        {
                            // Determine if the cell contains a formula
                            string formula = cell.Formula;
                            if (!string.IsNullOrEmpty(formula))
                            {
                                foreach (string func in targetFunctions)
                                {
                                    if (formula.IndexOf(func, StringComparison.OrdinalIgnoreCase) >= 0)
                                    {
                                        matchedFormulas.Add(new FormulaInfo
                                        {
                                            SheetName = sheet.Name,
                                            CellName = cell.Name,
                                            Formula = formula
                                        });
                                        break; // stop checking other functions for this cell
                                    }
                                }
                            }
                        }
                    }

                    // Output results to console
                    Console.WriteLine($"Total formulas containing target functions: {matchedFormulas.Count}");
                    foreach (var info in matchedFormulas)
                    {
                        Console.WriteLine($"Sheet: {info.SheetName}, Cell: {info.CellName}, Formula: {info.Formula}");
                    }

                    // If an output file is specified, write results to a new worksheet
                    if (!string.IsNullOrWhiteSpace(outputPath))
                    {
                        const string resultSheetName = "FilteredFormulas";
                        int resultSheetIndex = workbook.Worksheets.Add();
                        Worksheet resultSheet = workbook.Worksheets[resultSheetIndex];
                        resultSheet.Name = resultSheetName;

                        // Header row
                        resultSheet.Cells[0, 0].PutValue("Sheet");
                        resultSheet.Cells[0, 1].PutValue("Cell");
                        resultSheet.Cells[0, 2].PutValue("Formula");

                        // Data rows
                        for (int i = 0; i < matchedFormulas.Count; i++)
                        {
                            int row = i + 1;
                            resultSheet.Cells[row, 0].PutValue(matchedFormulas[i].SheetName);
                            resultSheet.Cells[row, 1].PutValue(matchedFormulas[i].CellName);
                            resultSheet.Cells[row, 2].PutValue(matchedFormulas[i].Formula);
                        }

                        // Adjust column widths
                        resultSheet.AutoFitColumns();

                        // Save workbook with results
                        workbook.Save(outputPath);
                        Console.WriteLine($"Filtered formulas saved to \"{outputPath}\" in worksheet \"{resultSheetName}\".");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        // DTO for matched formula information
        private class FormulaInfo
        {
            public string SheetName { get; set; } = string.Empty;
            public string CellName { get; set; } = string.Empty;
            public string Formula { get; set; } = string.Empty;
        }
    }
}
