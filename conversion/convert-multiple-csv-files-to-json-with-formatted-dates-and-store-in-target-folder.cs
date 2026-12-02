// Title: Batch convert CSV files to JSON with ISO‑8601 dates using Aspose.Cells in C#
// Common Searches: C# batch convert all CSV files in a folder to JSON using Aspose.Cells with ISO date format | How to load CSV with TxtLoadOptions and output formatted dates in JSON via Aspose.Cells | Convert CSV to JSON preserving numeric and DateTime types in .NET | Aspose.Cells example for processing multiple CSV files and writing indented JSON files | C# program to read CSV, format dates as yyyy-MM-dd and save each file as JSON
// Tags: Aspose.Cells batch CSV to JSON conversion | TxtLoadOptions CSV loading C# | ISO 8601 date formatting in JSON output | preserve numeric types during CSV to JSON | write JSON files to target directory C# | process multiple CSV files in a folder Aspose.Cells

using System;
using System.IO;
using System.Collections.Generic;
using System.Text.Json;
using Aspose.Cells;

namespace CsvToJsonConverter
{
    // The C# utility scans an input directory for .csv files, loads each using Aspose.Cells with TxtLoadOptions (comma separator, text qualifier, date and numeric conversion), reads headers, formats DateTime cells as ISO‑8601 (yyyy-MM-dd), preserves numeric values, serializes rows to indented JSON, and writes a .json file with the same base name to a specified output folder.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: CsvToJsonConverter <inputFolder> <outputFolder>");
                return;
            }

            string inputFolder = args[0];
            string outputFolder = args[1];

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Error: Input folder does not exist: {inputFolder}");
                return;
            }

            // Ensure output folder exists
            Directory.CreateDirectory(outputFolder);

            // Get all CSV files in the input folder (non‑recursive)
            string[] csvFiles = Directory.GetFiles(inputFolder, "*.csv", SearchOption.TopDirectoryOnly);
            if (csvFiles.Length == 0)
            {
                Console.WriteLine($"No CSV files found in folder: {inputFolder}");
                return;
            }

            foreach (string csvPath in csvFiles)
            {
                try
                {
                    Console.WriteLine($"Processing file: {Path.GetFileName(csvPath)}");

                    // Load CSV using Aspose.Cells with explicit TxtLoadOptions
                    TxtLoadOptions loadOptions = new TxtLoadOptions
                    {
                        Separator = ',',               // CSV separator
                        HasTextQualifier = true,       // Respect quoted fields
                        ConvertDateTimeData = true,    // Attempt to parse dates
                        ConvertNumericData = true      // Attempt to parse numbers
                    };

                    // Verify the CSV file exists before loading
                    if (!File.Exists(csvPath))
                    {
                        Console.WriteLine($"Warning: File not found {csvPath}. Skipping.");
                        continue;
                    }

                    Workbook workbook = new Workbook(csvPath, loadOptions);
                    Worksheet sheet = workbook.Worksheets[0];

                    // Determine the used range
                    int maxRow = sheet.Cells.MaxDataRow;
                    int maxCol = sheet.Cells.MaxDataColumn;

                    if (maxRow < 0 || maxCol < 0)
                    {
                        Console.WriteLine($"Warning: File {Path.GetFileName(csvPath)} appears to be empty. Skipping.");
                        continue;
                    }

                    // Read header row (assumed to be the first row)
                    List<string> headers = new List<string>();
                    for (int col = 0; col <= maxCol; col++)
                    {
                        string header = sheet.Cells[0, col].StringValue;
                        if (string.IsNullOrWhiteSpace(header))
                        {
                            header = $"Column{col + 1}";
                        }
                        headers.Add(header);
                    }

                    // Build a list of row dictionaries
                    List<Dictionary<string, object>> rows = new List<Dictionary<string, object>>();

                    for (int row = 1; row <= maxRow; row++)
                    {
                        var rowDict = new Dictionary<string, object>();
                        bool hasAnyData = false;

                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = sheet.Cells[row, col];
                            object value;

                            // Handle date formatting explicitly
                            if (cell.Type == CellValueType.IsDateTime)
                            {
                                // Format dates as ISO yyyy-MM-dd
                                value = cell.DateTimeValue.ToString("yyyy-MM-dd");
                            }
                            else if (cell.Type == CellValueType.IsNumeric)
                            {
                                // Preserve numeric type
                                value = cell.DoubleValue;
                            }
                            else
                            {
                                // Treat everything else as string (including empty)
                                value = cell.StringValue;
                            }

                            string key = headers[col];
                            rowDict[key] = value;

                            if (value != null && !string.IsNullOrEmpty(value.ToString()))
                                hasAnyData = true;
                        }

                        // Skip completely empty rows
                        if (hasAnyData)
                            rows.Add(rowDict);
                    }

                    // Serialize to JSON with indented formatting
                    var jsonOptions = new JsonSerializerOptions
                    {
                        WriteIndented = true
                    };

                    string json = JsonSerializer.Serialize(rows, jsonOptions);

                    // Write JSON to target folder with same base name
                    string jsonFileName = Path.GetFileNameWithoutExtension(csvPath) + ".json";
                    string jsonPath = Path.Combine(outputFolder, jsonFileName);
                    File.WriteAllText(jsonPath, json);

                    Console.WriteLine($"Successfully written JSON to: {jsonPath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing file '{Path.GetFileName(csvPath)}': {ex.Message}");
                    Console.WriteLine(ex.StackTrace);
                }
            }

            Console.WriteLine("Processing completed.");
        }
    }
}
