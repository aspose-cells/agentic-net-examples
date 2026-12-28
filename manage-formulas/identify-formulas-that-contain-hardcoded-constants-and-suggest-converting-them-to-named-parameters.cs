using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace FormulaConstantAnalyzer
{
    class Program
    {
        /// <summary>
        /// Entry point. Expects one argument: path to the Excel file to analyze.
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: FormulaConstantAnalyzer <excel-file-path>");
                return;
            }

            string filePath = args[0];
            if (!File.Exists(filePath))
            {
                Console.WriteLine($"Error: File not found -> {filePath}");
                return;
            }

            Workbook workbook;
            try
            {
                // Load the workbook
                workbook = new Workbook(filePath);
                Console.WriteLine($"Loaded workbook: {Path.GetFileName(filePath)}");
                Console.WriteLine();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // Regex to find numeric literals that are not part of cell references.
            Regex numberRegex = new Regex(@"(?<![A-Za-z])\b\d+(\.\d+)?\b", RegexOptions.Compiled);

            // Map to avoid duplicate named parameters.
            Dictionary<string, string> constantNameMap = new Dictionary<string, string>();
            int constantCounter = 1;

            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;
                foreach (Cell cell in cells)
                {
                    if (cell.IsFormula && !string.IsNullOrWhiteSpace(cell.Formula))
                    {
                        string formula = cell.Formula;
                        MatchCollection matches = numberRegex.Matches(formula);
                        if (matches.Count > 0)
                        {
                            Console.WriteLine($"Worksheet: {sheet.Name}");
                            Console.WriteLine($"Cell: {cell.Name} (Address: {cell.Name})");
                            Console.WriteLine($"Original Formula: {formula}");

                            List<string> constantsInFormula = new List<string>();
                            foreach (Match m in matches)
                            {
                                string constant = m.Value;
                                if (!constantsInFormula.Contains(constant))
                                    constantsInFormula.Add(constant);
                            }

                            Console.WriteLine("Detected hard‑coded constants: " + string.Join(", ", constantsInFormula));

                            foreach (string constValue in constantsInFormula)
                            {
                                if (!constantNameMap.TryGetValue(constValue, out string constName))
                                {
                                    constName = $"CONST_{constantCounter++}";
                                    constantNameMap[constValue] = constName;

                                    // Ensure the hidden constants sheet exists.
                                    Worksheet constSheet = workbook.Worksheets["_Constants"];
                                    if (constSheet == null)
                                    {
                                        constSheet = workbook.Worksheets.Add("_Constants");
                                    }
                                    constSheet.IsVisible = false;

                                    // Determine the next free row.
                                    int row = constSheet.Cells.MaxDataRow + 1;
                                    try
                                    {
                                        constSheet.Cells[row, 0].PutValue(double.Parse(constValue, CultureInfo.InvariantCulture));
                                    }
                                    catch (Exception ex)
                                    {
                                        Console.WriteLine($"Failed to parse constant '{constValue}': {ex.Message}");
                                        continue;
                                    }

                                    // Create a global name that points to the cell.
                                    string refersTo = $"=_Constants!${CellReference.ConvertNumToColString(0)}${row + 1}";
                                    try
                                    {
                                        // Add the name and then set its RefersTo property.
                                        int nameIndex = workbook.Worksheets.Names.Add(constName);
                                        Name name = workbook.Worksheets.Names[nameIndex];
                                        name.RefersTo = refersTo;
                                    }
                                    catch (Exception ex)
                                    {
                                        Console.WriteLine($"Failed to add named range '{constName}': {ex.Message}");
                                    }
                                }

                                Console.WriteLine($"  Suggestion: Replace {constValue} with named parameter \"{constName}\"");
                            }

                            Console.WriteLine(new string('-', 60));
                        }
                    }
                }
            }

            // Save a copy with the created named parameters.
            string outputPath = Path.Combine(
                Path.GetDirectoryName(filePath) ?? Environment.CurrentDirectory,
                Path.GetFileNameWithoutExtension(filePath) + "_with_named_params.xlsx");

            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved with named parameters (if any) to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }

    /// <summary>
    /// Helper class to convert column index to Excel column letters.
    /// </summary>
    internal static class CellReference
    {
        public static string ConvertNumToColString(int colIndex)
        {
            // colIndex is zero‑based
            int dividend = colIndex + 1;
            string columnName = string.Empty;
            while (dividend > 0)
            {
                int modulo = (dividend - 1) % 26;
                columnName = Convert.ToChar(65 + modulo) + columnName;
                dividend = (dividend - modulo) / 26;
            }
            return columnName;
        }
    }
}