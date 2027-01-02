using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using System.Text.Json.Serialization;
using Aspose.Cells;

namespace ExportValidatedCellsToJson
{
    // Simple DTO that represents a validated cell for JSON output
    public class ValidatedCellInfo
    {
        public string Address { get; set; } = string.Empty;          // e.g. "A1"
        public object? Value { get; set; }                           // raw value (string, double, DateTime, etc.)
        public string ValueType { get; set; } = string.Empty;       // type of the value
        public ValidationType ValidationType { get; set; }          // e.g. WholeNumber, List, etc.
        public string? Formula { get; set; }                         // if the cell contains a formula
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Expect two arguments: input Excel file path and output JSON file path
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: ExportValidatedCellsToJson <input.xlsx> <output.json>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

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
                    // Work with the first worksheet (adjust as needed)
                    Worksheet worksheet = workbook.Worksheets[0];
                    Cells cells = worksheet.Cells;

                    // Determine the used range to limit iteration.
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    List<ValidatedCellInfo> validatedCells = new List<ValidatedCellInfo>();

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];

                            // Skip empty cells early
                            if (cell == null || cell.Type == CellValueType.IsNull)
                                continue;

                            // Check if the cell has a validation rule attached
                            Validation validation = cell.GetValidation();

                            // If a validation rule exists, add the cell info
                            if (validation != null)
                            {
                                ValidatedCellInfo info = new ValidatedCellInfo
                                {
                                    Address = cell.Name,
                                    Value = GetCellRawValue(cell),
                                    ValueType = cell.Type.ToString(),
                                    ValidationType = validation.Type,
                                    Formula = cell.IsFormula ? cell.Formula : null
                                };

                                validatedCells.Add(info);
                            }
                        }
                    }

                    // Serialize the list to JSON
                    var jsonOptions = new JsonSerializerOptions
                    {
                        WriteIndented = true,
                        Converters = { new JsonStringEnumConverter() }
                    };

                    string json = JsonSerializer.Serialize(validatedCells, jsonOptions);

                    // Ensure the output directory exists
                    string outputDir = Path.GetDirectoryName(outputPath);
                    if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                    {
                        Directory.CreateDirectory(outputDir);
                    }

                    // Write JSON to the output file
                    File.WriteAllText(outputPath, json);

                    Console.WriteLine($"Export completed. {validatedCells.Count} validated cell(s) written to \"{outputPath}\".");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Retrieves the raw value of a cell in a form suitable for JSON serialization.
        /// Handles numbers, dates, booleans, strings, and formulas.
        /// </summary>
        private static object? GetCellRawValue(Cell cell)
        {
            try
            {
                if (cell.IsFormula)
                {
                    // Force calculation if needed
                    if (cell.Value == null)
                    {
                        // Cell.Calculate requires CalculationOptions in recent versions
                        CalculationOptions calcOptions = new CalculationOptions();
                        cell.Calculate(calcOptions);
                    }
                    return cell.Value;
                }

                // Direct value based on cell type
                return cell.Value;
            }
            catch (Exception ex)
            {
                // Return the exception message as a fallback value
                return $"Error retrieving value: {ex.Message}";
            }
        }
    }
}