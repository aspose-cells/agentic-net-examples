// Title: How to catch and log parsing errors from a custom CSV date parser using Aspose.Cells for .NET
// Common Searches: C# catch FormatException from ICustomParser when loading CSV with Aspose.Cells | log parsing errors while importing CSV with custom date parser in Aspose.Cells .NET | handle CSV load exceptions using TxtLoadOptions and custom parsers in Aspose.Cells | Aspose.Cells .NET custom parser error handling for CSV files | debug CSV import failures with custom ICustomParser in Aspose.Cells
// Tags: custom CSV parser exception handling Aspose.Cells | TxtLoadOptions custom parser error logging | ICustomParser FormatException handling | CSV to workbook loading with custom date parser | Aspose.Cells CSV import error management

using System;
using System.IO;
using System.Globalization;
using Aspose.Cells;

namespace CsvCustomParserDemo
{
    // Custom parser that tries to parse a date in "yyyy-MM-dd" format.
    // Throws an exception if the value cannot be parsed.
    // Demonstrates configuring TxtLoadOptions with a custom ICustomParser that parses dates, loading a CSV file into an Aspose.Cells Workbook inside a try‑catch block, and logging any parsing or loading exceptions such as FormatException to the console.
    public class DateParser : ICustomParser
    {
        public bool Parse(string value, out object result)
        {
            // Trim possible surrounding quotes
            string trimmed = value?.Trim('\"') ?? string.Empty;

            // Attempt to parse the date; if it fails, throw to simulate a parsing error.
            if (DateTime.TryParseExact(trimmed, "yyyy-MM-dd", CultureInfo.InvariantCulture,
                                      DateTimeStyles.None, out DateTime dt))
            {
                result = dt;
                return true;
            }

            // Simulate a parsing exception – this will be caught by the outer try/catch.
            throw new FormatException($"Unable to parse '{value}' as a date with format yyyy-MM-dd.");
        }

        // Required by ICustomParser – not used in this demo.
        public object ParseObject(string value)
        {
            return Parse(value, out object result) ? result : null;
        }

        // Returns a description of the format this parser handles.
        public string GetFormat()
        {
            return "Date (yyyy-MM-dd)";
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Path to the CSV file to be loaded.
            // Ensure the file exists in the same directory as the executable or provide a full path.
            string csvFilePath = "sample.csv";

            // Prepare load options with a custom parser for the first column.
            TxtLoadOptions loadOptions = new TxtLoadOptions(LoadFormat.Csv)
            {
                Separator = ',',               // Standard CSV separator
                HasTextQualifier = true,       // Handles quoted fields
                // Assign the custom parser to the first column; null means default parser for others.
                PreferredParsers = new ICustomParser[] { new DateParser(), null }
            };

            try
            {
                // Attempt to load the CSV file using the specified options.
                Workbook workbook = new Workbook(csvFilePath, loadOptions);
                Console.WriteLine("CSV file loaded successfully.");

                // Demonstrate that data was parsed.
                Worksheet ws = workbook.Worksheets[0];
                Cells cells = ws.Cells;

                // Print the first few rows (up to 5) to the console.
                Console.WriteLine("First 5 rows of the loaded worksheet:");
                for (int row = 0; row < Math.Min(5, cells.MaxRow + 1); row++)
                {
                    for (int col = 0; col <= cells.MaxColumn; col++)
                    {
                        Console.Write($"{cells[row, col].StringValue}\t");
                    }
                    Console.WriteLine();
                }
            }
            catch (Exception ex)
            {
                // Catch any parsing or loading exceptions and log them.
                Console.WriteLine("An error occurred while loading the CSV file:");
                Console.WriteLine($"Message: {ex.Message}");
                Console.WriteLine($"StackTrace: {ex.StackTrace}");
            }
        }
    }
}
