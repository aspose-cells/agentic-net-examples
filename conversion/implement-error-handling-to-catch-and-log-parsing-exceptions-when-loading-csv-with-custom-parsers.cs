// Title: Implement try-catch logging for CSV parsing errors using a custom ICustomParser in Aspose.Cells (C#)
// Common Searches: C# Aspose.Cells catch parsing exception when loading CSV with TxtLoadOptions | log CSV load errors using a custom integer parser in Aspose.Cells .NET | handle format exceptions from ICustomParser while importing CSV into a Workbook | Aspose.Cells TxtLoadOptions custom parser error handling example | write parsing failures to a file during CSV to Excel conversion with Aspose.Cells
// Tags: Aspose.Cells CSV parsing exception handling | C# TxtLoadOptions custom parser error logging | custom ICustomParser format exception handling | CSV to Workbook loading with error capture | logging parsing failures Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;

namespace CsvCustomParserDemo
{
    // Custom parser that attempts to parse integer values.
    // If parsing fails, it throws an exception which will be caught during loading.
    // The sample defines an IntParser that implements ICustomParser and throws a FormatException for non‑integer values, configures TxtLoadOptions to use this parser for the first CSV column, and wraps the Workbook load call in a try‑catch block that logs any parsing exceptions to the console and optionally to a file. After a successful load it prints the first few rows, with additional error handling for post‑load processing.
    public class IntParser : ICustomParser
    {
        public bool Parse(string value, out object result)
        {
            // Try to parse integer; if fails, throw to simulate parsing exception.
            if (int.TryParse(value, out int intResult))
            {
                result = intResult;
                return true;
            }

            // Simulate a parsing failure by throwing an exception.
            throw new FormatException($"Unable to parse '{value}' as integer.");
        }

        public object ParseObject(string value)
        {
            // This method is not used by Aspose.Cells when the above Parse method is implemented,
            // but we provide a simple fallback.
            if (int.TryParse(value, out int intResult))
                return intResult;
            return value;
        }

        public string GetFormat()
        {
            return "Integer";
        }
    }

    class Program
    {
        // Simple logger that writes to console and optionally to a log file.
        private static void Log(string message, string logFilePath = null)
        {
            Console.WriteLine(message);
            if (!string.IsNullOrEmpty(logFilePath))
            {
                try
                {
                    File.AppendAllText(logFilePath, $"{DateTime.Now:u} - {message}{Environment.NewLine}");
                }
                catch
                {
                    // Swallow any logging errors to avoid secondary failures.
                }
            }
        }

        static void Main(string[] args)
        {
            // Expect the CSV file path as the first argument.
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: CsvCustomParserDemo <csvFilePath> [logFilePath]");
                return;
            }

            string csvFilePath = args[0];
            string logFilePath = args.Length > 1 ? args[1] : null;

            if (!File.Exists(csvFilePath))
            {
                Log($"Error: CSV file not found at '{csvFilePath}'.", logFilePath);
                return;
            }

            // Configure TxtLoadOptions with a custom parser for the first column.
            TxtLoadOptions loadOptions = new TxtLoadOptions(LoadFormat.Csv)
            {
                Separator = ',',               // Standard CSV separator
                HasTextQualifier = true,       // Respect quoted fields
                PreferredParsers = new ICustomParser[] { new IntParser(), null } // First column uses IntParser
            };

            Workbook workbook = null;

            try
            {
                // Load the CSV file using the configured options.
                workbook = new Workbook(csvFilePath, loadOptions);
                Log("CSV file loaded successfully.", logFilePath);
            }
            catch (Exception ex)
            {
                // Catch any exception that occurs during parsing/loading.
                Log($"Parsing exception caught while loading CSV: {ex.Message}", logFilePath);
                Log($"Stack Trace: {ex.StackTrace}", logFilePath);
                // Depending on requirements, you might want to exit or continue with a fallback.
                return;
            }

            // If loading succeeded, demonstrate accessing the data.
            try
            {
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Output the first few rows to verify parsing.
                int rowsToShow = Math.Min(5, cells.MaxRow + 1);
                for (int row = 0; row < rowsToShow; row++)
                {
                    string rowValues = "";
                    for (int col = 0; col <= cells.MaxColumn; col++)
                    {
                        var cell = cells[row, col];
                        rowValues += cell.Value?.ToString() ?? "null";
                        if (col < cells.MaxColumn) rowValues += ", ";
                    }
                    Log($"Row {row + 1}: {rowValues}", logFilePath);
                }
            }
            catch (Exception ex)
            {
                Log($"Unexpected error while processing workbook: {ex.Message}", logFilePath);
            }
        }
    }
}
