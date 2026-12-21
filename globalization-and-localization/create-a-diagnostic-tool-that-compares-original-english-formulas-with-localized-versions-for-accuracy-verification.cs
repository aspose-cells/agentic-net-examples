// Title: C# tool for comparing English and localized Excel formulas and exporting mismatches to CSV using Aspose.Cells
// Common Searches: how to validate formula localization between two .xlsx files with Aspose.Cells in C# | C# program to generate CSV report of formula differences in English and localized workbooks | compare internal and localized formulas in Excel using Aspose.Cells API | detect extra worksheets and formula mismatches in a localized Excel workbook C# | Aspose.Cells formula localization diagnostic utility example
// Tags: compare workbook formulas Aspose.Cells C# | formula localization verification Excel | export formula mismatch report CSV | detect extra worksheets Aspose.Cells | validate English vs localized formulas | cell formula comparison utility

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace FormulaLocalizationDiagnostic
{
    // The example loads an English‑language workbook and its localized counterpart with Aspose.Cells, walks through each worksheet and cell, compares both the internal (English) formulas and their localized representations, records any mismatches—including missing or extra worksheets—and writes the findings to the console and optionally to a CSV file.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Insufficient arguments.");
                Console.WriteLine("Usage: FormulaLocalizationDiagnostic.exe <EnglishWorkbookPath> <LocalizedWorkbookPath> [ReportCsvPath]");
                return;
            }

            string englishPath = args[0];
            string localizedPath = args[1];
            string reportPath = args.Length >= 3 ? args[2] : null;

            if (!File.Exists(englishPath))
            {
                Console.WriteLine($"English workbook not found: {englishPath}");
                return;
            }

            if (!File.Exists(localizedPath))
            {
                Console.WriteLine($"Localized workbook not found: {localizedPath}");
                return;
            }

            try
            {
                // Load workbooks
                Workbook wbEnglish = new Workbook(englishPath);
                Workbook wbLocalized = new Workbook(localizedPath);

                List<string> mismatches = new List<string>();
                mismatches.Add("Worksheet,CellAddress,EnglishFormula,LocalizedFormula,EnglishFormulaLocal,LocalizedFormulaLocal,Issue");

                int sheetCount = Math.Max(wbEnglish.Worksheets.Count, wbLocalized.Worksheets.Count);

                for (int sheetIndex = 0; sheetIndex < sheetCount; sheetIndex++)
                {
                    if (sheetIndex >= wbEnglish.Worksheets.Count)
                    {
                        mismatches.Add($"{sheetIndex + 1},, , , , ,Localized workbook has extra worksheet \"{wbLocalized.Worksheets[sheetIndex].Name}\"");
                        continue;
                    }

                    if (sheetIndex >= wbLocalized.Worksheets.Count)
                    {
                        mismatches.Add($"{sheetIndex + 1},, , , , ,English workbook has extra worksheet \"{wbEnglish.Worksheets[sheetIndex].Name}\"");
                        continue;
                    }

                    Worksheet wsEng = wbEnglish.Worksheets[sheetIndex];
                    Worksheet wsLoc = wbLocalized.Worksheets[sheetIndex];
                    Cells cellsEng = wsEng.Cells;
                    Cells cellsLoc = wsLoc.Cells;

                    int maxRow = Math.Max(cellsEng.MaxDataRow, cellsLoc.MaxDataRow);
                    int maxCol = Math.Max(cellsEng.MaxDataColumn, cellsLoc.MaxDataColumn);

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cellEng = cellsEng[row, col];
                            Cell cellLoc = cellsLoc[row, col];

                            // Determine cell address (fallback to R1C1 style if both names are null)
                            string address = cellEng?.Name ?? cellLoc?.Name ?? $"R{row + 1}C{col + 1}";

                            bool engHasFormula = cellEng != null && cellEng.IsFormula;
                            bool locHasFormula = cellLoc != null && cellLoc.IsFormula;

                            // Skip cells without formulas in both workbooks
                            if (!engHasFormula && !locHasFormula)
                                continue;

                            string engFormula = engHasFormula ? cellEng.Formula : string.Empty;
                            string locFormula = locHasFormula ? cellLoc.Formula : string.Empty;

                            string engFormulaLocal = engHasFormula ? cellEng.FormulaLocal : string.Empty;
                            string locFormulaLocal = locHasFormula ? cellLoc.FormulaLocal : string.Empty;

                            // Compare internal (English) formulas
                            if (!string.Equals(engFormula, locFormula, StringComparison.OrdinalIgnoreCase))
                            {
                                mismatches.Add($"{wsEng.Name},{address},{engFormula},{locFormula},{engFormulaLocal},{locFormulaLocal},English formula mismatch");
                                continue; // No need to check localized representation if internal differs
                            }

                            // Compare localized representations (may be empty if not saved with localization)
                            if (!string.Equals(engFormulaLocal, locFormulaLocal, StringComparison.OrdinalIgnoreCase))
                            {
                                mismatches.Add($"{wsEng.Name},{address},{engFormula},{locFormula},{engFormulaLocal},{locFormulaLocal},Localized formula mismatch");
                            }
                        }
                    }
                }

                // Output summary
                Console.WriteLine("Formula localization diagnostic completed.");
                Console.WriteLine($"Total mismatches found: {mismatches.Count - 1}");

                foreach (var line in mismatches)
                {
                    // Skip header when printing to console
                    if (line.StartsWith("Worksheet,"))
                        continue;

                    Console.WriteLine(line);
                }

                // Write CSV report if a path was provided
                if (!string.IsNullOrWhiteSpace(reportPath))
                {
                    try
                    {
                        File.WriteAllLines(reportPath, mismatches);
                        Console.WriteLine($"Report written to: {reportPath}");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to write report file: {ex.Message}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred during processing: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
