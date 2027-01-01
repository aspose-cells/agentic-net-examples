// Title: Perform a case‑insensitive search for the word “invoice” across all workbook‑scoped named ranges using Aspose.Cells for .NET (C#)
// Common Searches: c# Aspose.Cells find cells containing 'invoice' in workbook scoped named ranges | search case-insensitive text in Excel named ranges with Aspose.Cells .NET | list all occurrences of a keyword inside named ranges using Aspose.Cells C# | how to iterate over workbook scoped named ranges and filter by string value in Aspose.Cells | export cells that match a text pattern from named ranges to a text file using Aspose.Cells
// Tags: case-insensitive search in Aspose.Cells named ranges | iterate workbook scoped named ranges C# | extract cells containing keyword Aspose.Cells | output matching cells to text file Aspose.Cells | filter string cells by keyword in Excel workbook

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace NamedRangeInvoiceSearch
{
    // The example loads an Excel workbook with Aspose.Cells, enumerates every workbook‑scoped named range, retrieves each underlying cell range, scans string cells for the word “invoice” using a case‑insensitive comparison, records the matching cell addresses and values, prints the results, and optionally writes them to a specified text file.
    class Program
    {
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: NamedRangeInvoiceSearch <input.xlsx> [output.txt]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1 ? args[1] : null;

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: File not found – {inputPath}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Collect matches
                List<string> matches = new List<string>();

                // Iterate over all workbook‑scoped named ranges
                foreach (Name namedRange in workbook.Worksheets.Names)
                {
                    // Obtain the actual range object; GetRange returns null if the name does not refer to a range
                    Aspose.Cells.Range range = namedRange.GetRange();
                    if (range == null)
                        continue; // skip names that refer to formulas, constants, etc.

                    // Scan each cell inside the range
                    for (int r = 0; r < range.RowCount; r++)
                    {
                        for (int c = 0; c < range.ColumnCount; c++)
                        {
                            Cell cell = range[r, c];
                            if (cell.Type == CellValueType.IsString)
                            {
                                string cellText = cell.StringValue;
                                if (!string.IsNullOrEmpty(cellText) &&
                                    cellText.IndexOf("invoice", StringComparison.OrdinalIgnoreCase) >= 0)
                                {
                                    // Build a descriptive line
                                    string address = $"{cell.Worksheet.Name}!{cell.Name}";
                                    string line = $"NamedRange: \"{namedRange.Text}\" | Cell: {address} | Value: \"{cellText}\"";
                                    matches.Add(line);
                                }
                            }
                        }
                    }
                }

                // Output results
                if (matches.Count == 0)
                {
                    Console.WriteLine("No occurrences of the word \"invoice\" were found in any workbook‑scoped named range.");
                }
                else
                {
                    Console.WriteLine($"Found {matches.Count} occurrence(s) of the word \"invoice\":");
                    foreach (string line in matches)
                    {
                        Console.WriteLine(line);
                    }

                    if (!string.IsNullOrEmpty(outputPath))
                    {
                        try
                        {
                            File.WriteAllLines(outputPath, matches);
                            Console.WriteLine($"Results written to: {outputPath}");
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Failed to write results to file: {ex.Message}");
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
            }
        }
    }
}
