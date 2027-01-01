// Title: Extract the Keywords built‑in document property from an Excel workbook and build a JSON inverted index of cell locations using Aspose.Cells for .NET
// Common Searches: how to read the Keywords built‑in document property from an Excel file with Aspose.Cells in C# | create an inverted index of keyword occurrences in Excel cells using Aspose.Cells | export a keyword‑to‑cell address map to JSON in a .NET console application | scan all worksheets for specific keywords defined in document properties with Aspose.Cells | generate a searchable keyword index from Excel workbook metadata in C#
// Tags: Aspose.Cells read built-in Keywords property | C# build inverted keyword index from Excel | Excel cell search by document property keywords | serialize keyword index to JSON with .NET | scan worksheets for keyword matches Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Json;
using Aspose.Cells;
using Aspose.Cells.Properties;

namespace KeywordsSearchIndex
{
    // The example loads an Excel workbook with Aspose.Cells, retrieves the built‑in Keywords property, parses the comma/semicolon‑separated list, scans every worksheet for cells containing each keyword, builds an inverted index mapping keywords to cell addresses, displays the results, and optionally writes the index to a formatted JSON file.
    class Program
    {
        static void Main(string[] args)
        {
            if (args == null || args.Length < 1)
            {
                Console.WriteLine("Error: Missing required argument.");
                Console.WriteLine("Usage: KeywordsSearchIndex.exe <inputWorkbookPath> [outputIndexPath]");
                return;
            }

            string workbookPath = args[0];
            string outputPath = args.Length >= 2 ? args[1] : null;

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);
                Console.WriteLine($"Workbook loaded: {workbookPath}");

                // Retrieve the built‑in Keywords property
                DocumentProperty keywordsProp = workbook.BuiltInDocumentProperties["Keywords"];
                string rawKeywords = keywordsProp?.Value?.ToString() ?? string.Empty;

                if (string.IsNullOrWhiteSpace(rawKeywords))
                {
                    Console.WriteLine("Warning: No Keywords property found or it is empty.");
                }
                else
                {
                    Console.WriteLine($"Raw Keywords value: \"{rawKeywords}\"");
                }

                // Split the keywords (comma or semicolon separated) and clean them
                List<string> keywords = rawKeywords
                    .Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries)
                    .Select(k => k.Trim())
                    .Where(k => !string.IsNullOrEmpty(k))
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .ToList();

                Console.WriteLine($"Parsed {keywords.Count} keyword(s): {string.Join(", ", keywords)}");

                // Build a simple inverted index: keyword -> list of cell addresses containing the keyword
                Dictionary<string, List<string>> index = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);

                // Initialize index entries
                foreach (string kw in keywords)
                {
                    index[kw] = new List<string>();
                }

                // Scan all worksheets and cells
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;
                    foreach (Cell cell in cells)
                    {
                        if (cell.Type != CellValueType.IsString)
                            continue;

                        string cellText = cell.StringValue;
                        if (string.IsNullOrEmpty(cellText))
                            continue;

                        foreach (string kw in keywords)
                        {
                            if (cellText.IndexOf(kw, StringComparison.OrdinalIgnoreCase) >= 0)
                            {
                                string address = $"{sheet.Name}!{cell.Name}";
                                index[kw].Add(address);
                            }
                        }
                    }
                }

                // Display the index
                Console.WriteLine("\nSearch Index:");
                foreach (var kvp in index)
                {
                    Console.WriteLine($"Keyword: \"{kvp.Key}\"");
                    if (kvp.Value.Count == 0)
                    {
                        Console.WriteLine("  No occurrences found.");
                    }
                    else
                    {
                        foreach (string loc in kvp.Value)
                        {
                            Console.WriteLine($"  {loc}");
                        }
                    }
                }

                // Optionally persist the index as JSON
                if (!string.IsNullOrWhiteSpace(outputPath))
                {
                    var jsonOptions = new JsonSerializerOptions { WriteIndented = true };
                    string json = JsonSerializer.Serialize(index, jsonOptions);
                    File.WriteAllText(outputPath, json);
                    Console.WriteLine($"\nIndex written to JSON file: {outputPath}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: An exception occurred - {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
