// Title: How to load a CSV file with high‑precision decimal numbers using TxtLoadOptions.PreferredParsers and a custom ICustomParser in Aspose.Cells for .NET
// Common Searches: Aspose.Cells load CSV with custom numeric parser to keep decimal precision | C# TxtLoadOptions PreferredParsers example for high precision numbers | Preserve large decimal values when importing CSV into Aspose.Cells workbook | Set KeepPrecision and custom ICustomParser for CSV loading in Aspose.Cells .NET | Configure TxtLoadOptions to use a decimal parser for the first column of a CSV file
// Tags: TxtLoadOptions PreferredParsers CSV decimal parsing | ICustomParser implementation for precise numbers | KeepPrecision setting Aspose.Cells .NET | CSV to Workbook import with exact numeric values | high‑precision decimal handling Aspose.Cells

using System;
using System.Globalization;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsPreferredParsersDemo
{
    // Custom numeric parser that preserves precision using decimal
    // Shows how to implement a PreciseNumericParser that implements ICustomParser, configure TxtLoadOptions with KeepPrecision and PreferredParsers for CSV, load CSV data from a memory stream into a Workbook, and verify that high‑precision numbers are retained as decimals rather than being converted to double.
    internal class PreciseNumericParser : ICustomParser
    {
        // Try to parse the string value as a decimal.
        // Return true if parsing succeeds, false otherwise.
        public bool Parse(string value, out object result)
        {
            // Trim whitespace and use invariant culture for consistent parsing
            string trimmed = value?.Trim();
            if (decimal.TryParse(trimmed, NumberStyles.Number, CultureInfo.InvariantCulture, out decimal dec))
            {
                result = dec;
                return true;
            }

            // If parsing fails, fall back to original string
            result = value;
            return false;
        }

        // Direct parsing method used by Aspose.Cells internally.
        public object ParseObject(string value)
        {
            // Reuse the Parse method logic
            if (Parse(value, out object result))
                return result;
            return value;
        }

        // Description of the format this parser handles.
        public string GetFormat()
        {
            return "PreciseNumeric (Decimal)";
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Sample CSV data containing a high‑precision number and a regular integer.
                // The first column will be parsed by our custom numeric parser,
                // the second column will use the default parser (which may convert to double).
                string csvContent =
                    "PreciseNumber,RegularNumber\n" +
                    "\"12345678901234567890.1234567890\",12345\n" +
                    "\"98765432109876543210.9876543210\",67890";

                // Convert the CSV string to a memory stream (UTF‑8 encoding)
                using (MemoryStream csvStream = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(csvContent)))
                {
                    // Create TxtLoadOptions for CSV format
                    TxtLoadOptions loadOptions = new TxtLoadOptions(LoadFormat.Csv)
                    {
                        // Ensure the parser keeps the exact numeric precision
                        KeepPrecision = true,

                        // Use comma as separator (default for CSV, but set explicitly)
                        Separator = ',',
                        SeparatorString = ",",

                        // Assign our custom parser to the first column.
                        // The array length determines how many columns get explicit parsers.
                        // The last parser in the array is used for all remaining columns.
                        PreferredParsers = new ICustomParser[] { new PreciseNumericParser() }
                    };

                    // Load the workbook using the configured options
                    Workbook workbook = new Workbook(csvStream, loadOptions);
                    Worksheet sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    // Output the parsed values and their types to verify precision handling
                    Console.WriteLine("=== Parsed CSV Data ===");
                    for (int row = 0; row < cells.MaxDataRow + 1; row++)
                    {
                        for (int col = 0; col < cells.MaxDataColumn + 1; col++)
                        {
                            Cell cell = cells[row, col];
                            string address = cell.Name;
                            string type = cell.Type.ToString();
                            string valueRepresentation;

                            switch (cell.Type)
                            {
                                case CellValueType.IsNumeric:
                                    // When parsed as numeric, Aspose.Cells stores it as double by default.
                                    // Our custom parser returns a decimal, which Aspose.Cells keeps as a string
                                    // representation of the decimal to preserve precision.
                                    valueRepresentation = cell.Value?.ToString() ?? "null";
                                    break;
                                case CellValueType.IsString:
                                    valueRepresentation = cell.StringValue;
                                    break;
                                default:
                                    valueRepresentation = cell.Value?.ToString() ?? "null";
                                    break;
                            }

                            Console.WriteLine($"{address} | Type: {type} | Value: {valueRepresentation}");
                        }
                    }

                    // Optionally, save the workbook to verify the result in Excel
                    string outputPath = "ParsedCsvWithPreferredParsers.xlsx";
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"\nWorkbook saved to '{outputPath}'.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the CSV:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
