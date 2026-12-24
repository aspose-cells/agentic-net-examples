using System;
using System.IO;
using System.Collections.Generic;
using Aspose.Cells;

namespace FormulaDependencyExport
{
    class Program
    {
        /// <summary>
        /// Exports the formula dependency matrix of a workbook to a CSV file.
        /// Each row in the CSV represents a single dependency in the form:
        /// FormulaCellAddress,PrecedentCellAddress
        /// </summary>
        /// <param name="args">
        /// args[0] - Path to the input workbook (any format supported by Aspose.Cells).
        /// args[1] - Path to the output CSV file.
        /// </param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args == null || args.Length < 2)
            {
                Console.WriteLine("Usage: FormulaDependencyExport <inputWorkbookPath> <outputCsvPath>");
                return;
            }

            string inputPath = args[0];
            string outputCsvPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // List to hold dependency records
                var dependencies = new List<(string FormulaCell, string PrecedentCell)>();

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;

                    // Iterate through all used cells
                    foreach (Cell cell in cells)
                    {
                        // Process only cells that contain a formula
                        if (!string.IsNullOrEmpty(cell.Formula))
                        {
                            try
                            {
                                // Retrieve precedents for the current formula cell
                                // GetPrecedents returns a ReferredAreaCollection
                                ReferredAreaCollection precedentAreas = cell.GetPrecedents();

                                if (precedentAreas != null && precedentAreas.Count > 0)
                                {
                                    foreach (ReferredArea area in precedentAreas)
                                    {
                                        for (int row = area.StartRow; row <= area.EndRow; row++)
                                        {
                                            for (int col = area.StartColumn; col <= area.EndColumn; col++)
                                            {
                                                string precedentAddress = cells[row, col].Name; // e.g., "A1"
                                                string formulaAddress = cell.Name;               // e.g., "C5"
                                                dependencies.Add((formulaAddress, precedentAddress));
                                            }
                                        }
                                    }
                                }
                            }
                            catch (Exception ex)
                            {
                                // Log but continue processing other cells
                                Console.WriteLine($"Warning: Could not retrieve precedents for cell {cell.Name}. {ex.Message}");
                            }
                        }
                    }
                }

                // Write dependencies to CSV
                try
                {
                    using (var writer = new StreamWriter(outputCsvPath, false, System.Text.Encoding.UTF8))
                    {
                        // CSV header
                        writer.WriteLine("FormulaCell,PrecedentCell");

                        foreach (var dep in dependencies)
                        {
                            // Escape commas if needed (addresses never contain commas, but keep it safe)
                            writer.WriteLine($"{EscapeCsv(dep.FormulaCell)},{EscapeCsv(dep.PrecedentCell)}");
                        }
                    }

                    Console.WriteLine($"Successfully exported {dependencies.Count} dependencies to \"{outputCsvPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error writing CSV file: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Escapes a CSV field according to RFC 4180.
        /// </summary>
        private static string EscapeCsv(string field)
        {
            if (field == null)
                return string.Empty;

            if (field.Contains(",") || field.Contains("\"") || field.Contains("\n") || field.Contains("\r"))
            {
                string escaped = field.Replace("\"", "\"\"");
                return $"\"{escaped}\"";
            }

            return field;
        }
    }
}