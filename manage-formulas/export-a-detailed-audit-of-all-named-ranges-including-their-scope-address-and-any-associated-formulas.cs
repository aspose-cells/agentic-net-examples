using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using Aspose.Cells;

namespace NamedRangeAudit
{
    class Program
    {
        // Alias to avoid ambiguity with System.Range (C# 8.0 feature)
        private static readonly Type AsposeRangeType = typeof(Aspose.Cells.Range);

        /// <summary>
        /// Entry point of the program.
        /// Expects a single argument – the path to the Excel file to be audited.
        /// If no argument is supplied, it will look for "input.xlsx" in the executable directory.
        /// The audit is written to the console and also saved as "NamedRangesAudit.csv".
        /// </summary>
        static void Main(string[] args)
        {
            // Determine the workbook file to process
            string workbookPath = args.Length > 0 ? args[0] : "input.xlsx";

            if (!File.Exists(workbookPath))
            {
                Console.Error.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);

                // Prepare CSV output path
                string csvPath = Path.Combine(
                    Path.GetDirectoryName(workbookPath) ?? Environment.CurrentDirectory,
                    "NamedRangesAudit.csv");

                using (StreamWriter csvWriter = new StreamWriter(csvPath, false, Encoding.UTF8))
                {
                    // Write CSV header
                    csvWriter.WriteLine("Name,Scope,Address,Formulas");

                    // Access the collection of defined names (named ranges)
                    NameCollection definedNames = workbook.Worksheets.Names;

                    if (definedNames == null || definedNames.Count == 0)
                    {
                        Console.WriteLine("No named ranges were found in the workbook.");
                        return;
                    }

                    Console.WriteLine($"Found {definedNames.Count} named range(s).");
                    Console.WriteLine();

                    // Iterate through each defined name
                    foreach (Name definedName in definedNames)
                    {
                        try
                        {
                            // For simplicity treat all as workbook‑level
                            string scope = "Workbook";

                            // Retrieve the actual Range object for the name
                            Aspose.Cells.Range range = workbook.Worksheets.GetRangeByName(definedName.Text);
                            if (range == null)
                            {
                                Console.WriteLine($"Name: {definedName.Text} (Scope: {scope}) – Unable to resolve to a single range.");
                                csvWriter.WriteLine($"{EscapeCsv(definedName.Text)},{EscapeCsv(scope)},,");
                                continue;
                            }

                            string address = range.Address;

                            // Collect formulas inside the range
                            List<string> formulaEntries = new List<string>();
                            for (int r = 0; r < range.RowCount; r++)
                            {
                                for (int c = 0; c < range.ColumnCount; c++)
                                {
                                    Cell cell = range[r, c];
                                    if (!string.IsNullOrEmpty(cell.Formula))
                                    {
                                        formulaEntries.Add($"{cell.Name}:{cell.Formula}");
                                    }
                                }
                            }

                            string formulasCsv = string.Join(";", formulaEntries.Select(EscapeCsv));

                            // Output to console
                            Console.WriteLine($"Name   : {definedName.Text}");
                            Console.WriteLine($"Scope  : {scope}");
                            Console.WriteLine($"Address: {address}");
                            if (formulaEntries.Count > 0)
                            {
                                Console.WriteLine("Formulas:");
                                foreach (string entry in formulaEntries)
                                {
                                    Console.WriteLine($"  {entry}");
                                }
                            }
                            else
                            {
                                Console.WriteLine("Formulas: (none)");
                            }
                            Console.WriteLine(new string('-', 40));

                            // Write to CSV
                            csvWriter.WriteLine($"{EscapeCsv(definedName.Text)},{EscapeCsv(scope)},{EscapeCsv(address)},{formulasCsv}");
                        }
                        catch (Exception exName)
                        {
                            Console.Error.WriteLine($"Error processing named range \"{definedName?.Text}\": {exName.Message}");
                        }
                    }
                }

                Console.WriteLine();
                Console.WriteLine($"Audit completed. CSV file saved to: {csvPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An unexpected error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Escapes a value for safe inclusion in a CSV file.
        /// Encloses the value in double quotes if it contains a comma, quote or newline,
        /// and doubles any embedded double quotes.
        /// </summary>
        private static string EscapeCsv(string value)
        {
            if (value == null)
                return string.Empty;

            bool mustQuote = value.Contains(',') || value.Contains('"') || value.Contains('\n') || value.Contains('\r');
            if (mustQuote)
            {
                string escaped = value.Replace("\"", "\"\"");
                return $"\"{escaped}\"";
            }
            return value;
        }
    }
}