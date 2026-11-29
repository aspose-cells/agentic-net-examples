// Title: C# program to validate Excel workbook formulas and export error cells to a CSV report using Aspose.Cells
// Common Searches: Aspose.Cells C# find cells with #DIV/0! or other formula errors in a workbook | how to generate a CSV list of formula errors from an Excel file with Aspose.Cells | C# calculate all formulas and capture error values using Aspose.Cells | scan all worksheets for formula errors and export results to CSV in .NET | detect and report Excel formula errors programmatically with Aspose.Cells
// Tags: Aspose.Cells formula error detection | Aspose.Cells CSV error report generation | Aspose.Cells workbook calculation | Aspose.Cells cell iteration | CellValueType.IsError handling

using System;
using System.IO;
using System.Collections.Generic;
using System.Text;
using Aspose.Cells;

namespace FormulaValidator
{
    // The example loads an Excel workbook with Aspose.Cells, forces a full formula calculation, iterates through every worksheet cell, identifies cells whose Type is IsError, collects sheet name, cell address, formula text, and the error string, and writes these details to a UTF‑8 CSV file with proper escaping.
    class Program
    {
        private class FormulaErrorInfo
        {
            public string SheetName { get; set; } = string.Empty;
            public string CellName { get; set; } = string.Empty;
            public string Formula { get; set; } = string.Empty;
            public string ErrorValue { get; set; } = string.Empty;
        }

        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // Argument handling
            // ------------------------------------------------------------
            if (args.Length < 1 || args.Length > 2)
            {
                Console.WriteLine("Usage: FormulaValidator.exe <inputWorkbookPath> [outputReportPath]");
                Console.WriteLine("  <inputWorkbookPath>   Path to the Excel workbook to be validated.");
                Console.WriteLine("  [outputReportPath]    Optional path for the CSV report. Default: FormulaErrorsReport.csv");
                return;
            }

            string inputPath = args[0];
            string reportPath = args.Length == 2 ? args[1] : "FormulaErrorsReport.csv";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // ------------------------------------------------------------
                // Load workbook
                // ------------------------------------------------------------
                Console.WriteLine($"Loading workbook \"{inputPath}\"...");
                Workbook workbook = new Workbook(inputPath);

                // ------------------------------------------------------------
                // Calculate all formulas (this will also populate error values)
                // ------------------------------------------------------------
                Console.WriteLine("Calculating all formulas...");
                workbook.CalculateFormula();

                // ------------------------------------------------------------
                // Scan for formula errors
                // ------------------------------------------------------------
                List<FormulaErrorInfo> errors = new List<FormulaErrorInfo>();

                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    int maxRow = sheet.Cells.MaxDataRow;
                    int maxCol = sheet.Cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = sheet.Cells[row, col];

                            // Skip cells without a formula
                            if (string.IsNullOrEmpty(cell.Formula))
                                continue;

                            // After calculation, a cell that resulted in an error will have Type == CellValueType.IsError
                            if (cell.Type == CellValueType.IsError)
                            {
                                errors.Add(new FormulaErrorInfo
                                {
                                    SheetName = sheet.Name,
                                    CellName = cell.Name,
                                    Formula = cell.Formula,
                                    ErrorValue = cell.StringValue // e.g., "#DIV/0!"
                                });
                            }
                        }
                    }
                }

                // ------------------------------------------------------------
                // Write report
                // ------------------------------------------------------------
                Console.WriteLine($"Found {errors.Count} formula error(s). Writing report to \"{reportPath}\"...");

                try
                {
                    using (StreamWriter writer = new StreamWriter(reportPath, false, Encoding.UTF8))
                    {
                        // CSV header
                        writer.WriteLine("SheetName,CellName,Formula,ErrorValue");

                        foreach (var err in errors)
                        {
                            // Escape double quotes in fields
                            string sheetEsc = EscapeCsv(err.SheetName);
                            string cellEsc = EscapeCsv(err.CellName);
                            string formulaEsc = EscapeCsv(err.Formula);
                            string errorEsc = EscapeCsv(err.ErrorValue);

                            writer.WriteLine($"{sheetEsc},{cellEsc},{formulaEsc},{errorEsc}");
                        }
                    }

                    Console.WriteLine("Report generation completed.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Failed to write the report:");
                    Console.WriteLine(ex.Message);
                }

                if (errors.Count > 0)
                {
                    Console.WriteLine("Sample of problematic cells:");
                    foreach (var err in errors.GetRange(0, Math.Min(5, errors.Count)))
                    {
                        Console.WriteLine($"  Sheet: {err.SheetName}, Cell: {err.CellName}, Formula: {err.Formula}, Error: {err.ErrorValue}");
                    }
                }
                else
                {
                    Console.WriteLine("No formula errors detected.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static string EscapeCsv(string field)
        {
            if (field == null)
                return string.Empty;

            bool mustQuote = field.Contains(",") || field.Contains("\"") || field.Contains("\r") || field.Contains("\n");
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
