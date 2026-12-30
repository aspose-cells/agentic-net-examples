using System;
using System.IO;
using System.Text;
using System.Text.Json;
using System.Collections.Generic;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Validate arguments
        if (args.Length < 1 || args.Length > 2)
        {
            Console.WriteLine("Usage: Program <inputDirectory> [outputDirectory]");
            return;
        }

        string inputDir = args[0];
        string outputDir = args.Length == 2 ? args[1] : inputDir;

        if (!Directory.Exists(inputDir))
        {
            Console.WriteLine($"Error: Input directory \"{inputDir}\" does not exist.");
            return;
        }

        if (!Directory.Exists(outputDir))
        {
            try
            {
                Directory.CreateDirectory(outputDir);
                Console.WriteLine($"Created output directory \"{outputDir}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: Unable to create output directory \"{outputDir}\": {ex.Message}");
                return;
            }
        }

        string[] jsonFiles = Directory.GetFiles(inputDir, "*.json", SearchOption.TopDirectoryOnly);
        if (jsonFiles.Length == 0)
        {
            Console.WriteLine("No JSON files found in the specified input directory.");
            return;
        }

        foreach (string jsonFilePath in jsonFiles)
        {
            try
            {
                Console.WriteLine($"Processing \"{Path.GetFileName(jsonFilePath)}\"...");

                // Read JSON content
                string jsonContent = File.ReadAllText(jsonFilePath, Encoding.UTF8);
                using JsonDocument doc = JsonDocument.Parse(jsonContent);

                // Determine if root element is an array or a single object
                JsonElement root = doc.RootElement;
                List<Dictionary<string, JsonElement>> records = new List<Dictionary<string, JsonElement>>();

                if (root.ValueKind == JsonValueKind.Array)
                {
                    foreach (JsonElement element in root.EnumerateArray())
                    {
                        if (element.ValueKind != JsonValueKind.Object)
                            continue; // Skip non-object entries

                        var dict = new Dictionary<string, JsonElement>();
                        foreach (JsonProperty prop in element.EnumerateObject())
                        {
                            dict[prop.Name] = prop.Value;
                        }
                        records.Add(dict);
                    }
                }
                else if (root.ValueKind == JsonValueKind.Object)
                {
                    var dict = new Dictionary<string, JsonElement>();
                    foreach (JsonProperty prop in root.EnumerateObject())
                    {
                        dict[prop.Name] = prop.Value;
                    }
                    records.Add(dict);
                }
                else
                {
                    Console.WriteLine($"Warning: JSON root is neither an array nor an object. Skipping file.");
                    continue;
                }

                if (records.Count == 0)
                {
                    Console.WriteLine("Warning: No records found in JSON file. Skipping.");
                    continue;
                }

                // Determine headers (union of all keys)
                HashSet<string> headerSet = new HashSet<string>();
                foreach (var rec in records)
                {
                    foreach (var key in rec.Keys)
                        headerSet.Add(key);
                }
                List<string> headers = new List<string>(headerSet);
                headers.Sort(StringComparer.Ordinal); // Consistent order

                // Create workbook and fill data
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Write header row
                for (int col = 0; col < headers.Count; col++)
                {
                    cells[0, col].PutValue(headers[col]);
                }

                // Write data rows
                for (int row = 0; row < records.Count; row++)
                {
                    var record = records[row];
                    for (int col = 0; col < headers.Count; col++)
                    {
                        string header = headers[col];
                        if (record.TryGetValue(header, out JsonElement value))
                        {
                            // Simple conversion based on JSON value kind
                            switch (value.ValueKind)
                            {
                                case JsonValueKind.String:
                                    cells[row + 1, col].PutValue(value.GetString());
                                    break;
                                case JsonValueKind.Number:
                                    if (value.TryGetInt64(out long l))
                                        cells[row + 1, col].PutValue(l);
                                    else if (value.TryGetDouble(out double d))
                                        cells[row + 1, col].PutValue(d);
                                    else
                                        cells[row + 1, col].PutValue(value.GetRawText());
                                    break;
                                case JsonValueKind.True:
                                case JsonValueKind.False:
                                    cells[row + 1, col].PutValue(value.GetBoolean());
                                    break;
                                case JsonValueKind.Null:
                                    cells[row + 1, col].PutValue(string.Empty);
                                    break;
                                default:
                                    // For arrays or objects, store the raw JSON text
                                    cells[row + 1, col].PutValue(value.GetRawText());
                                    break;
                            }
                        }
                        else
                        {
                            // Missing column in this record
                            cells[row + 1, col].PutValue(string.Empty);
                        }
                    }
                }

                // Prepare CSV save options
                TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.Csv);
                saveOptions.Separator = ',';
                saveOptions.ExportAllSheets = false;

                // Determine output CSV path
                string csvFileName = Path.GetFileNameWithoutExtension(jsonFilePath) + ".csv";
                string csvFilePath = Path.Combine(outputDir, csvFileName);

                // Save as CSV
                workbook.Save(csvFilePath, saveOptions);
                Console.WriteLine($"Saved CSV to \"{csvFilePath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing \"{jsonFilePath}\": {ex.Message}");
            }
        }

        Console.WriteLine("Batch conversion completed.");
    }
}