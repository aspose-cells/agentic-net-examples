// Title: Generate a CSV report of Excel formulas with external links using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# list formulas that reference external workbooks and export to CSV | C# detect external file paths in Excel formulas with Aspose.Cells | Create a report of external link formulas in an Excel file using Aspose.Cells .NET | Extract formulas containing '[File.xlsx]' references from a workbook with Aspose.Cells | Save external reference formulas to a CSV file in a .NET application
// Tags: Aspose.Cells external link formula extraction | CSV export of external workbook references | detect external references in Excel formulas C# | Workbook.ExternalLinks enumeration Aspose.Cells | match formula to external data source Aspose.Cells

using System;
using System.IO;
using System.Collections.Generic;
using Aspose.Cells;

namespace ExternalFormulaReport
{
    // The example loads an Excel workbook with Aspose.Cells, sets the workbook FileName to resolve relative links, collects all external link data sources, scans every worksheet and cell for formulas containing external references (e.g., '[File.xlsx]' or URLs), matches each formula to its source file path, and writes a CSV report with columns for worksheet, cell address, formula text, and the external file path.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Error: No input workbook path supplied.");
                Console.WriteLine("Usage: ExternalFormulaReport.exe <inputWorkbookPath> [outputReportPath]");
                return;
            }

            string inputPath = args[0];
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            string outputPath = args.Length > 1 ? args[1] : Path.Combine(Directory.GetCurrentDirectory(), "ExternalFormulasReport.csv");

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                // Setting FileName helps Aspose.Cells resolve relative external references
                workbook.FileName = inputPath;

                // Gather external link data sources for quick lookup
                List<string> externalDataSources = new List<string>();
                foreach (ExternalLink link in workbook.Worksheets.ExternalLinks)
                {
                    if (!string.IsNullOrEmpty(link.DataSource))
                    {
                        externalDataSources.Add(link.DataSource);
                    }
                }

                // Prepare report lines
                List<string> reportLines = new List<string>();
                // Header
                reportLines.Add("Worksheet,Cell,Formula,ExternalFilePath");

                // Iterate through all worksheets and cells
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;
                    foreach (Cell cell in cells)
                    {
                        if (!cell.IsFormula)
                            continue;

                        string formula = cell.Formula;
                        if (IsExternalFormula(formula))
                        {
                            // Determine which external file(s) the formula refers to
                            List<string> matchedFiles = MatchExternalFiles(formula, externalDataSources);
                            // If no match found, still output the formula with an empty external path
                            if (matchedFiles.Count == 0)
                            {
                                reportLines.Add($"{EscapeCsv(sheet.Name)},{EscapeCsv(cell.Name)},{EscapeCsv(formula)},{EscapeCsv(string.Empty)}");
                            }
                            else
                            {
                                foreach (string externalPath in matchedFiles)
                                {
                                    reportLines.Add($"{EscapeCsv(sheet.Name)},{EscapeCsv(cell.Name)},{EscapeCsv(formula)},{EscapeCsv(externalPath)}");
                                }
                            }
                        }
                    }
                }

                // Write report to file
                File.WriteAllLines(outputPath, reportLines);
                Console.WriteLine($"Report generated successfully: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
            }
        }

        /// <summary>
        /// Determines whether a formula string likely contains an external reference.
        /// Simple heuristic: looks for '[' and ']' characters (typical for external workbook references)
        /// or for "http://" / "https://" patterns.
        /// </summary>
        private static bool IsExternalFormula(string formula)
        {
            if (string.IsNullOrEmpty(formula))
                return false;

            // Typical external reference: ='[ExternalFile.xlsx]Sheet1'!A1
            if (formula.Contains("[") && formula.Contains("]"))
                return true;

            // URL based external reference
            if (formula.IndexOf("http://", StringComparison.OrdinalIgnoreCase) >= 0 ||
                formula.IndexOf("https://", StringComparison.OrdinalIgnoreCase) >= 0)
                return true;

            return false;
        }

        /// <summary>
        /// Attempts to match external file paths from the workbook's external link collection
        /// with the given formula. Returns a list of matching file paths (may be empty).
        /// </summary>
        private static List<string> MatchExternalFiles(string formula, List<string> externalDataSources)
        {
            List<string> matches = new List<string>();
            foreach (string source in externalDataSources)
            {
                // Compare by file name (case‑insensitive) because the formula may contain only the file name.
                string sourceFileName = Path.GetFileName(source);
                if (!string.IsNullOrEmpty(sourceFileName) &&
                    formula.IndexOf(sourceFileName, StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    matches.Add(source);
                }
                else
                {
                    // In some cases the formula may contain the full path.
                    if (formula.IndexOf(source, StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        matches.Add(source);
                    }
                }
            }
            return matches;
        }

        /// <summary>
        /// Escapes a CSV field by surrounding it with double quotes if needed and escaping internal quotes.
        /// </summary>
        private static string EscapeCsv(string field)
        {
            if (field == null)
                return string.Empty;

            bool mustQuote = field.Contains(",") || field.Contains("\"") || field.Contains("\n") || field.Contains("\r");
            if (mustQuote)
            {
                string escaped = field.Replace("\"", "\"\"");
                return $"\"{escaped}\"";
            }
            else
            {
                return field;
            }
        }
    }
}
