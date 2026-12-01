// Title: Loading CSV with high‑precision decimals using a custom NumericParser and TxtLoadOptions.PreferredParsers in Aspose.Cells for .NET
// Common Searches: Aspose.Cells preserve decimal precision when importing CSV in C# | Assign a column‑specific custom numeric parser with TxtLoadOptions.PreferredParsers | Disable automatic double conversion for CSV data in Aspose.Cells | How to keep numeric precision using KeepPrecision and ConvertNumericData flags | Load CSV from memory stream with custom parser in Aspose.Cells .NET
// Tags: custom numeric parser Aspose.Cells | TxtLoadOptions PreferredParsers CSV | keep precision CSV import Aspose.Cells | disable double conversion Aspose.Cells | column specific parser configuration .NET

using System;
using System.Globalization;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCustomParserDemo
{
    // Custom numeric parser that preserves precision using Decimal
    // The example creates a NumericParser that implements ICustomParser to convert string values to Decimal, configures TxtLoadOptions for CSV with ConvertNumericData disabled and KeepPrecision enabled, assigns the custom parser to the second column via PreferredParsers, loads the CSV from a memory stream into a Workbook, prints each cell's value and type, and saves the workbook as an XLSX file.
    public class NumericParser : ICustomParser
    {
        // Attempt to parse the string value into a Decimal.
        // Returns true if parsing succeeds, false otherwise.
        public bool Parse(string value, out object result)
        {
            // Trim whitespace and remove any surrounding quotes
            string trimmed = value?.Trim().Trim('\"');

            // Try to parse as Decimal with invariant culture
            if (Decimal.TryParse(trimmed, NumberStyles.Number, CultureInfo.InvariantCulture, out decimal dec))
            {
                result = dec;
                return true;
            }

            // Fallback: treat as string if it cannot be parsed as a number
            result = trimmed;
            return false;
        }

        // Direct parsing without the out parameter (used internally by Aspose.Cells)
        public object ParseObject(string value)
        {
            Parse(value, out object result);
            return result;
        }

        // Description of the format this parser handles
        public string GetFormat()
        {
            return "Decimal (high precision)";
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Sample CSV data containing a high‑precision numeric value and a regular string column
            string csvData = "\"ID\",\"Amount\"\n" +
                             "1,12345678901234567890.123456789\n" +
                             "2,98765432109876543210.987654321";

            // Configure TxtLoadOptions for CSV loading
            TxtLoadOptions loadOptions = new TxtLoadOptions(LoadFormat.Csv)
            {
                // Ensure that numeric data is not automatically converted to double
                ConvertNumericData = false,
                // Keep the original precision of numeric values
                KeepPrecision = true,
                // Use a comma as the separator (default for CSV)
                Separator = ',',
                // Enable text qualifier handling (quotes around fields)
                HasTextQualifier = true,
                TextQualifier = '\"',
                // Assign the custom numeric parser to the second column (index 1)
                // parsers[0] -> column A, parsers[1] -> column B, etc.
                PreferredParsers = new ICustomParser[] { null, new NumericParser() }
            };

            try
            {
                // Load the CSV data from a memory stream using the configured options
                using (MemoryStream ms = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(csvData)))
                {
                    Workbook workbook = new Workbook(ms, loadOptions);
                    Worksheet sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    // Display the parsed values and their types
                    Console.WriteLine("Parsed CSV Content:");
                    for (int row = 0; row < cells.MaxDataRow + 1; row++)
                    {
                        string id = cells[row, 0].StringValue;
                        object amountObj = cells[row, 1].Value;
                        string amountDisplay = amountObj is Decimal dec
                            ? dec.ToString(CultureInfo.InvariantCulture)
                            : amountObj?.ToString() ?? "null";

                        Console.WriteLine($"Row {row + 1}: ID = {id} (Type: {cells[row, 0].Type}), " +
                                          $"Amount = {amountDisplay} (Type: {cells[row, 1].Type})");
                    }

                    // Optional: Save to an Excel file to verify the result visually
                    string outputPath = "CustomParserResult.xlsx";
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to '{outputPath}'.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while loading the CSV:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
