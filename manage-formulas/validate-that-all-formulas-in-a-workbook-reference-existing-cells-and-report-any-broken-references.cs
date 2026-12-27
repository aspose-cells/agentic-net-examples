using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace FormulaReferenceValidator
{
    class Program
    {
        /// <summary>
        /// Entry point. Expects the path to an Excel workbook as the first argument.
        /// If no argument is supplied, it looks for "input.xlsx" in the current directory.
        /// The program calculates all formulas, scans for #REF! errors, and reports any broken references.
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                // Resolve input file
                string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: File not found – \"{inputPath}\"");
                    return;
                }

                // Load workbook
                Workbook workbook;
                try
                {
                    workbook = new Workbook(inputPath);
                }
                catch (Exception loadEx)
                {
                    Console.WriteLine($"Failed to load workbook: {loadEx.Message}");
                    return;
                }

                Console.WriteLine($"Loaded workbook \"{inputPath}\" successfully.");

                // Force calculation of all formulas so that error values are materialized
                try
                {
                    workbook.CalculateFormula();
                    Console.WriteLine("All formulas have been calculated.");
                }
                catch (Exception calcEx)
                {
                    Console.WriteLine($"Formula calculation error: {calcEx.Message}");
                }

                // Collect broken formula information
                List<BrokenFormulaInfo> brokenFormulas = new List<BrokenFormulaInfo>();

                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;

                    // Determine the used range to limit iteration
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    // If the sheet is completely empty, skip
                    if (maxRow < 0 || maxCol < 0)
                        continue;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];
                            if (!cell.IsFormula)
                                continue;

                            // Detect #REF! errors via cell type or string value
                            bool isRefError = false;

                            if (cell.Type == CellValueType.IsError)
                            {
                                // Error cells return the error string (e.g., "#REF!")
                                string errStr = cell.StringValue;
                                if (errStr == "#REF!")
                                    isRefError = true;
                            }
                            else if (cell.Value is string s && s == "#REF!")
                            {
                                isRefError = true;
                            }

                            if (isRefError)
                            {
                                brokenFormulas.Add(new BrokenFormulaInfo
                                {
                                    WorksheetName = sheet.Name,
                                    CellName = cell.Name,
                                    Formula = cell.Formula,
                                    ErrorText = "Reference"
                                });
                            }
                        }
                    }
                }

                // Output results
                if (brokenFormulas.Count == 0)
                {
                    Console.WriteLine("No broken formula references were found.");
                }
                else
                {
                    Console.WriteLine($"Found {brokenFormulas.Count} broken formula reference(s):");
                    foreach (var info in brokenFormulas)
                    {
                        Console.WriteLine($"- Sheet: \"{info.WorksheetName}\", Cell: {info.CellName}, Formula: \"{info.Formula}\", Error: {info.ErrorText}");
                    }

                    // Write detailed report to a text file
                    string reportPath = "BrokenFormulasReport.txt";
                    try
                    {
                        using (StreamWriter writer = new StreamWriter(reportPath))
                        {
                            writer.WriteLine($"Broken Formula Report – Generated {DateTime.Now}");
                            writer.WriteLine($"Source Workbook: {Path.GetFullPath(inputPath)}");
                            writer.WriteLine();
                            foreach (var info in brokenFormulas)
                            {
                                writer.WriteLine($"Worksheet: {info.WorksheetName}");
                                writer.WriteLine($"Cell     : {info.CellName}");
                                writer.WriteLine($"Formula  : {info.Formula}");
                                writer.WriteLine($"Error    : {info.ErrorText}");
                                writer.WriteLine(new string('-', 40));
                            }
                        }

                        Console.WriteLine($"Detailed report written to \"{reportPath}\".");
                    }
                    catch (Exception ioEx)
                    {
                        Console.WriteLine($"Failed to write report: {ioEx.Message}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Simple DTO to hold information about a broken formula.
        /// </summary>
        private class BrokenFormulaInfo
        {
            public string? WorksheetName { get; set; }
            public string? CellName { get; set; }
            public string? Formula { get; set; }
            public string? ErrorText { get; set; }
        }
    }
}