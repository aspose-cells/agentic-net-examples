// Title: Generate a CSV report of formula errors in an Excel workbook using Aspose.Cells for .NET
// Common Searches: how to list cells with #DIV/0! errors using Aspose.Cells C# | Aspose.Cells C# generate CSV of invalid formulas in a workbook | detect and export Excel formula errors to CSV with Aspose.Cells .NET | C# code to scan a workbook for formula errors after calculation using Aspose.Cells | retrieve error cells after Workbook.CalculateFormula in Aspose.Cells
// Tags: Aspose.Cells formula error extraction | CSV export of Excel formula errors C# | Workbook.CalculateFormula Aspose.Cells | CellValueType.IsError handling Aspose.Cells | iterate worksheets cells for errors Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace FormulaValidationReport
{
    // The example loads an Excel workbook with Aspose.Cells, forces calculation of all formulas, iterates through each worksheet and cell, captures cells whose type is IsError, and records the worksheet name, cell address, formula text, and error message. It then writes these details to a CSV file (defaulting to the same folder as the input) and prints a console summary of the processed workbook and total errors found.
    class Program
    {
        private class FormulaErrorInfo
        {
            public string WorksheetName { get; set; }
            public string CellName { get; set; }
            public string Formula { get; set; }
            public string ErrorText { get; set; }
        }

        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // 1. Determine the input workbook path.
            // ------------------------------------------------------------
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: FormulaValidationReport.exe <input-workbook-path> [<output-report-path>]");
                return;
            }

            string inputPath = args[0];
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            // Optional output report path; default to CSV in the same folder.
            string reportPath = args.Length > 1 ? args[1] : Path.Combine(Path.GetDirectoryName(inputPath) ?? ".", "FormulaErrorsReport.csv");

            try
            {
                // ------------------------------------------------------------
                // 2. Load the workbook.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook(inputPath);

                // ------------------------------------------------------------
                // 3. Force calculation of all formulas.
                // ------------------------------------------------------------
                workbook.CalculateFormula();

                // ------------------------------------------------------------
                // 4. Scan all worksheets and cells for formula errors.
                // ------------------------------------------------------------
                List<FormulaErrorInfo> errors = new List<FormulaErrorInfo>();

                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;

                    // Iterate through all used cells to reduce overhead.
                    foreach (Cell cell in cells)
                    {
                        // Skip cells that do not contain a formula.
                        if (string.IsNullOrEmpty(cell.Formula))
                            continue;

                        // After calculation, a cell that resulted in an error will have
                        // CellValueType.IsError as its type.
                        if (cell.Type == CellValueType.IsError)
                        {
                            errors.Add(new FormulaErrorInfo
                            {
                                WorksheetName = sheet.Name,
                                CellName = cell.Name,
                                Formula = cell.Formula,
                                ErrorText = cell.StringValue // e.g. "#DIV/0!"
                            });
                        }
                    }
                }

                // ------------------------------------------------------------
                // 5. Generate the report.
                // ------------------------------------------------------------
                GenerateCsvReport(errors, reportPath);

                // ------------------------------------------------------------
                // 6. Output summary to console.
                // ------------------------------------------------------------
                Console.WriteLine($"Processed workbook: {Path.GetFileName(inputPath)}");
                Console.WriteLine($"Total formula errors found: {errors.Count}");
                Console.WriteLine($"Report written to: {reportPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Writes the list of formula errors to a CSV file.
        /// </summary>
        /// <param name="errors">Collection of error information.</param>
        /// <param name="outputPath">Destination CSV file path.</param>
        private static void GenerateCsvReport(List<FormulaErrorInfo> errors, string outputPath)
        {
            using (StreamWriter writer = new StreamWriter(outputPath, false))
            {
                // Header
                writer.WriteLine("Worksheet,Cell,Formula,Error");

                // Data rows
                foreach (var err in errors)
                {
                    // Escape commas in formula or error text by surrounding with double quotes.
                    string escapedFormula = EscapeForCsv(err.Formula);
                    string escapedError = EscapeForCsv(err.ErrorText);
                    writer.WriteLine($"{EscapeForCsv(err.WorksheetName)},{EscapeForCsv(err.CellName)},{escapedFormula},{escapedError}");
                }
            }
        }

        /// <summary>
        /// Escapes a string for CSV output (handles commas, quotes, newlines).
        /// </summary>
        private static string EscapeForCsv(string field)
        {
            if (field == null)
                return string.Empty;

            bool mustQuote = field.Contains(",") || field.Contains("\"") || field.Contains("\r") || field.Contains("\n");
            if (mustQuote)
            {
                string escaped = field.Replace("\"", "\"\"");
                return $"\"{escaped}\"";
            }
            return field;
        }
    }
}
