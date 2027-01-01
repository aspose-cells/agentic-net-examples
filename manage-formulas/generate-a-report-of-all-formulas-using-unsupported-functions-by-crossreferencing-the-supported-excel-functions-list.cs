// Title: Generate a CSV report of unsupported Excel functions in a workbook using Aspose.Cells for .NET (C#)
// Common Searches: how to generate a CSV report of unsupported Excel functions with Aspose.Cells in C# | list formulas that contain unknown functions in an Excel file using Aspose.Cells .NET | compare workbook formulas against a supported functions list programmatically in C# | extract function names from Excel formulas and validate with a custom function list using Aspose.Cells | create a console app that flags unsupported Excel functions in all worksheets with Aspose.Cells
// Tags: unsupported Excel function detection with Aspose.Cells | CSV export of formula validation results C# | regular expression extraction of function names from cell formulas | hashset based supported functions lookup in .NET | iterate all worksheets cells for formula analysis Aspose.Cells

using System;
using System.IO;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace UnsupportedFormulaReporter
{
    // The sample loads an Excel workbook and a text file of supported function names, scans every cell formula, extracts function identifiers via a regex, checks each against the supported list using a case‑insensitive HashSet, and writes a CSV file that lists the sheet, cell address, full formula and any unsupported functions found.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: UnsupportedFormulaReporter.exe <workbookPath> <supportedFunctionsPath>");
                return;
            }

            string workbookPath = args[0];
            string supportedFunctionsPath = args[1];

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                return;
            }

            if (!File.Exists(supportedFunctionsPath))
            {
                Console.WriteLine($"Error: Supported functions file not found at '{supportedFunctionsPath}'.");
                return;
            }

            // Load supported functions into a hash set (case‑insensitive)
            HashSet<string> supportedFunctions = LoadSupportedFunctions(supportedFunctionsPath);
            if (supportedFunctions == null)
            {
                Console.WriteLine("Failed to load supported functions list.");
                return;
            }

            // Load the workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(workbookPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook: {ex.Message}");
                return;
            }

            // Prepare report data
            List<ReportEntry> report = new List<ReportEntry>();

            // Regular expression to capture function names (e.g., SUM(, VLOOKUP(, etc.)
            // It matches a sequence of letters, numbers, underscores, or dots that appears before an opening parenthesis.
            Regex functionRegex = new Regex(@"([A-Z][A-Z0-9\.]*)\s*\(", RegexOptions.Compiled);

            // Iterate through all worksheets
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];
                        string formula = cell.Formula;

                        // Skip empty formulas
                        if (string.IsNullOrWhiteSpace(formula))
                            continue;

                        // Extract function names
                        HashSet<string> functionsInFormula = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                        foreach (Match match in functionRegex.Matches(formula))
                        {
                            if (match.Groups.Count > 1)
                            {
                                string funcName = match.Groups[1].Value;
                                functionsInFormula.Add(funcName);
                            }
                        }

                        // Determine unsupported functions
                        List<string> unsupported = new List<string>();
                        foreach (string func in functionsInFormula)
                        {
                            if (!supportedFunctions.Contains(func))
                            {
                                unsupported.Add(func);
                            }
                        }

                        if (unsupported.Count > 0)
                        {
                            report.Add(new ReportEntry
                            {
                                SheetName = sheet.Name,
                                CellAddress = cell.Name,
                                Formula = formula,
                                UnsupportedFunctions = string.Join(";", unsupported)
                            });
                        }
                    }
                }
            }

            // Output report
            if (report.Count == 0)
            {
                Console.WriteLine("No unsupported functions were found in the workbook.");
            }
            else
            {
                string reportPath = "UnsupportedFormulasReport.csv";
                try
                {
                    using (StreamWriter writer = new StreamWriter(reportPath))
                    {
                        writer.WriteLine("SheetName,CellAddress,Formula,UnsupportedFunctions");
                        foreach (var entry in report)
                        {
                            // Escape double quotes in formula
                            string escapedFormula = entry.Formula.Replace("\"", "\"\"");
                            writer.WriteLine($"\"{entry.SheetName}\",\"{entry.CellAddress}\",\"{escapedFormula}\",\"{entry.UnsupportedFunctions}\"");
                        }
                    }

                    Console.WriteLine($"Report generated with {report.Count} entries.");
                    Console.WriteLine($"Report saved to: {Path.GetFullPath(reportPath)}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error writing report file: {ex.Message}");
                }

                // Also print a concise summary to console
                Console.WriteLine("\nUnsupported Functions Summary:");
                foreach (var entry in report)
                {
                    Console.WriteLine($"{entry.SheetName}!{entry.CellAddress}: {entry.UnsupportedFunctions}");
                }
            }
        }

        /// <summary>
        /// Loads the supported functions from a plain‑text file.
        /// Each line should contain a single function name (e.g., SUM).
        /// Blank lines and lines starting with '#' are ignored.
        /// </summary>
        private static HashSet<string> LoadSupportedFunctions(string path)
        {
            try
            {
                var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (string rawLine in File.ReadAllLines(path))
                {
                    string line = rawLine.Trim();
                    if (string.IsNullOrEmpty(line) || line.StartsWith("#"))
                        continue;

                    set.Add(line);
                }
                return set;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error reading supported functions file: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// Simple DTO for report rows.
        /// </summary>
        private class ReportEntry
        {
            public string SheetName { get; set; }
            public string CellAddress { get; set; }
            public string Formula { get; set; }
            public string UnsupportedFunctions { get; set; }
        }
    }
}
