// Title: Convert JSON to CSV with a custom delimiter using Aspose.Cells JsonUtility in C#
// Common Searches: c# convert json file to csv with pipe delimiter using Aspose.Cells | asp.net core command line tool to transform json to csv with custom separator | import json array as table and export as csv using Aspose.Cells JsonUtility | set custom separator for TxtSaveOptions when saving workbook as csv in C# | how to read json from file and save as csv with semicolon delimiter using Aspose.Cells | batch convert multiple json files to csv with custom delimiter using Aspose.Cells library
// Tags: Aspose.Cells JsonUtility import JSON data | TxtSaveOptions set separator for CSV export | C# convert JSON array to CSV table | command‑line JSON to CSV Aspose.Cells | Workbook.Save CSV with custom delimiter

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Utility;
using Aspose.Cells.Saving;

namespace JsonToCsvConverter
{
    // A C# console program that accepts a JSON file path and a delimiter argument, validates the input, imports the JSON content into an in‑memory Aspose.Cells workbook using JsonUtility with ArrayAsTable enabled, configures TxtSaveOptions to use the specified delimiter, and saves the workbook as a CSV file with the same base name. The utility creates the output directory if necessary and reports success or errors to the console.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: JsonToCsvConverter <inputJsonPath> <delimiter>");
                return;
            }

            string jsonPath = args[0];
            string delimiterArg = args[1];

            if (!File.Exists(jsonPath))
            {
                Console.WriteLine($"Error: JSON file not found at '{jsonPath}'.");
                return;
            }

            // Use the first character of the delimiter argument (default to comma)
            char csvDelimiter = delimiterArg.Length > 0 ? delimiterArg[0] : ',';

            try
            {
                // Read JSON content
                string jsonContent = File.ReadAllText(jsonPath);

                // Create an in‑memory workbook
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Set JSON import options (treat arrays as tables)
                JsonLayoutOptions jsonOptions = new JsonLayoutOptions
                {
                    ArrayAsTable = true,
                    IgnoreTitle = false
                };

                // Import JSON data starting at cell A1
                JsonUtility.ImportData(jsonContent, worksheet.Cells, 0, 0, jsonOptions);

                // Configure CSV (text) save options with custom separator
                TxtSaveOptions txtOptions = new TxtSaveOptions
                {
                    Separator = csvDelimiter
                };

                // Determine output CSV path (same folder, same base name)
                string outputCsvPath = Path.ChangeExtension(jsonPath, ".csv");

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputCsvPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save as CSV using the text save options
                workbook.Save(outputCsvPath, txtOptions);

                Console.WriteLine($"Successfully converted '{jsonPath}' to CSV with delimiter '{csvDelimiter}'.");
                Console.WriteLine($"Output file: {outputCsvPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
