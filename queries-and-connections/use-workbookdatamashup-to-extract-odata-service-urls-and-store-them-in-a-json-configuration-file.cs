// Title: Extract OData service URLs from Power Query formulas in an Excel workbook and save them to a JSON file using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells extract OData endpoint URLs from Power Query mashup data | How to read Workbook.DataMashup formulas and export them to a JSON configuration file | Parse Excel workbook mashup to get OData service URLs with Aspose.Cells .NET | Save extracted OData URLs from Excel to a JSON config file in C# | Retrieve OData URLs from Excel Power Query using Aspose.Cells DataMashup API
// Tags: Workbook.DataMashup OData URL extraction | Power Query formula parsing Aspose.Cells | C# regex OData endpoint detection | JSON serialization of URL list .NET | Excel mashup data processing Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using System.Text.RegularExpressions;
using Aspose.Cells;
using Aspose.Cells.QueryTables;

namespace ODataUrlExtractor
{
    // The example loads an Excel workbook with Aspose.Cells, accesses its DataMashup to obtain Power Query formulas, uses a regular expression to find unique URLs containing "odata", and writes the collected URLs to an indented JSON file (odata_config.json). If the workbook lacks mashup data or formulas, an empty JSON array is created instead.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the workbook file to process
            string workbookPath = args.Length > 0 ? args[0] : "input.xlsx";

            if (!File.Exists(workbookPath))
            {
                Console.Error.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                Environment.Exit(1);
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);

                // Access mashup data (Power Query formulas)
                DataMashup mashup = workbook.DataMashup;
                if (mashup == null)
                {
                    // No mashup data – write empty configuration
                    WriteEmptyConfig();
                    return;
                }

                PowerQueryFormulaCollection formulas = mashup.PowerQueryFormulas;
                if (formulas == null || formulas.Count == 0)
                {
                    Console.WriteLine("No Power Query formulas found in the workbook.");
                    WriteEmptyConfig();
                    return;
                }

                // Prepare a list to collect OData URLs
                List<string> odataUrls = new List<string>();
                // Regex to capture URLs (basic pattern)
                Regex urlRegex = new Regex(@"https?://[^\s'""]+", RegexOptions.IgnoreCase | RegexOptions.Compiled);

                foreach (PowerQueryFormula formula in formulas)
                {
                    // FormulaDefinition may be null; guard against it
                    string definition = formula.FormulaDefinition;
                    if (string.IsNullOrEmpty(definition))
                        continue;

                    // Find all URLs in the definition
                    MatchCollection matches = urlRegex.Matches(definition);
                    foreach (Match match in matches)
                    {
                        string url = match.Value.TrimEnd(';', ')'); // clean trailing punctuation
                        if (url.IndexOf("odata", StringComparison.OrdinalIgnoreCase) >= 0 && !odataUrls.Contains(url))
                        {
                            odataUrls.Add(url);
                        }
                    }
                }

                // Write results to JSON configuration file
                string jsonOutputPath = "odata_config.json";
                string jsonContent = JsonSerializer.Serialize(odataUrls, new JsonSerializerOptions { WriteIndented = true });
                File.WriteAllText(jsonOutputPath, jsonContent);
                Console.WriteLine($"Extraction complete. {odataUrls.Count} OData URL(s) written to '{jsonOutputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Unhandled exception: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }

        private static void WriteEmptyConfig()
        {
            try
            {
                string jsonOutputPath = "odata_config.json";
                string emptyJson = JsonSerializer.Serialize(new List<string>(), new JsonSerializerOptions { WriteIndented = true });
                File.WriteAllText(jsonOutputPath, emptyJson);
                Console.WriteLine($"Empty configuration written to '{jsonOutputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to write empty configuration: {ex.Message}");
            }
        }
    }
}
