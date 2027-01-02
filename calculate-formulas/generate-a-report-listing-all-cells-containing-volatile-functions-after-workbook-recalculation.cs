using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Aspose.Cells;

namespace VolatileFunctionsReport
{
    class Program
    {
        /// <summary>
        /// Generates a report of all cells that contain volatile functions after workbook recalculation.
        /// The report is written to the console and saved as a CSV file named "VolatileCellsReport.csv".
        /// </summary>
        /// <param name="args">
        /// Optional command‑line argument: path to the input workbook.
        /// If omitted, the program looks for "input.xlsx" in the current directory.
        /// </param>
        static void Main(string[] args)
        {
            // Determine input file path
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Recalculate all formulas in the workbook
                workbook.CalculateFormula();

                // Prepare report data
                List<string> reportLines = new List<string>();
                reportLines.Add("Worksheet,Cell,Formula"); // CSV header

                // Iterate through each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Determine the used range to avoid scanning empty cells
                    int maxRow = sheet.Cells.MaxDataRow;
                    int maxCol = sheet.Cells.MaxDataColumn;

                    // If the sheet is completely empty, skip it
                    if (maxRow < 0 || maxCol < 0)
                        continue;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = sheet.Cells[row, col];

                            // Check if the cell contains a formula and that the formula uses a volatile function
                            if (cell.IsFormula && IsVolatileFormula(cell.Formula))
                            {
                                string line = $"{EscapeCsv(sheet.Name)},{EscapeCsv(cell.Name)},{EscapeCsv(cell.Formula)}";
                                reportLines.Add(line);
                                Console.WriteLine($"Worksheet: {sheet.Name}, Cell: {cell.Name}, Formula: {cell.Formula}");
                            }
                        }
                    }
                }

                // Write the report to a CSV file
                string outputPath = "VolatileCellsReport.csv";
                File.WriteAllLines(outputPath, reportLines);
                Console.WriteLine($"\nReport written to \"{outputPath}\". Total volatile cells found: {reportLines.Count - 1}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Determines whether a formula contains a volatile function.
        /// </summary>
        private static bool IsVolatileFormula(string formula)
        {
            if (string.IsNullOrEmpty(formula))
                return false;

            // List of common volatile functions in Excel
            string[] volatileFunctions = new[]
            {
                "NOW()", "TODAY()", "RAND()", "RANDBETWEEN()", "OFFSET()", "INDIRECT()", "INFO()", "CELL()", "AREAS()", "GETPIVOTDATA()"
            };

            // Simple case‑insensitive containment check
            string upperFormula = formula.ToUpperInvariant();
            return volatileFunctions.Any(v => upperFormula.Contains(v));
        }

        /// <summary>
        /// Escapes a string for safe inclusion in a CSV file.
        /// Encloses the value in double quotes if it contains a comma, quote, or newline,
        /// and doubles any embedded double‑quote characters.
        /// </summary>
        private static string EscapeCsv(string value)
        {
            if (value == null)
                return string.Empty;

            bool mustQuote = value.Contains(",") || value.Contains("\"") || value.Contains("\r") || value.Contains("\n");
            if (mustQuote)
            {
                string escaped = value.Replace("\"", "\"\"");
                return $"\"{escaped}\"";
            }
            else
            {
                return value;
            }
        }
    }
}