// Title: Read a UTF-16 encoded JSON file and export it to a UTF-8 CSV using Aspose.Cells in C#
// Common Searches: C# Aspose.Cells convert UTF-16 JSON array to CSV with UTF-8 encoding | How to read a Unicode (UTF-16) JSON file and save as CSV using Aspose.Cells | Export JSON data to CSV with specific encoding using TxtSaveOptions in C# | Aspose.Cells C# parse JSON and generate UTF-8 CSV file | Create CSV from JSON while handling missing properties in Aspose.Cells
// Tags: Aspose.Cells JSON to CSV conversion | UTF-16 JSON reading C# | TxtSaveOptions UTF-8 CSV export | parse JSON array into workbook cells | handle missing JSON properties Aspose.Cells

using System;
using System.IO;
using System.Text;
using System.Text.Json;
using System.Collections.Generic;
using Aspose.Cells;

namespace JsonToCsvConverter
{
    // The example reads a UTF-16 encoded JSON file containing an array of objects, extracts property names for headers, writes the data into an Aspose.Cells workbook, and saves the workbook as a UTF-8 encoded CSV using TxtSaveOptions. It creates the output directory if needed and gracefully handles various JSON value types and absent properties.
    class Program
    {
        static void Main(string[] args)
        {
            // Expect two arguments: input JSON file (UTF‑16) and output CSV file (UTF‑8)
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: JsonToCsvConverter <inputJsonUtf16Path> <outputCsvUtf8Path>");
                return;
            }

            string jsonPath = args[0];
            string csvPath = args[1];

            if (!File.Exists(jsonPath))
            {
                Console.WriteLine($"Error: Input file \"{jsonPath}\" does not exist.");
                return;
            }

            try
            {
                // 1. Read the JSON file using UTF‑16 encoding (Unicode)
                string jsonContent = File.ReadAllText(jsonPath, Encoding.Unicode);

                // 2. Parse JSON. Expect an array of objects.
                using JsonDocument doc = JsonDocument.Parse(jsonContent);
                JsonElement root = doc.RootElement;

                if (root.ValueKind != JsonValueKind.Array)
                {
                    Console.WriteLine("Error: JSON root element is not an array.");
                    return;
                }

                // 3. Determine column headers (property names) from the first element
                List<string> headers = new List<string>();
                if (root.GetArrayLength() > 0)
                {
                    JsonElement firstObj = root[0];
                    if (firstObj.ValueKind != JsonValueKind.Object)
                    {
                        Console.WriteLine("Error: Elements of the JSON array are not objects.");
                        return;
                    }

                    foreach (JsonProperty prop in firstObj.EnumerateObject())
                    {
                        headers.Add(prop.Name);
                    }
                }
                else
                {
                    Console.WriteLine("Warning: JSON array is empty. An empty CSV will be created.");
                }

                // 4. Create a workbook and fill cells
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Write header row
                for (int col = 0; col < headers.Count; col++)
                {
                    cells[0, col].PutValue(headers[col]);
                }

                // Write data rows
                int rowIndex = 1;
                foreach (JsonElement element in root.EnumerateArray())
                {
                    if (element.ValueKind != JsonValueKind.Object)
                        continue; // skip non‑object entries

                    for (int col = 0; col < headers.Count; col++)
                    {
                        string header = headers[col];
                        if (element.TryGetProperty(header, out JsonElement value))
                        {
                            // Simple handling based on JSON value kind
                            switch (value.ValueKind)
                            {
                                case JsonValueKind.String:
                                    cells[rowIndex, col].PutValue(value.GetString());
                                    break;
                                case JsonValueKind.Number:
                                    if (value.TryGetInt64(out long l))
                                        cells[rowIndex, col].PutValue(l);
                                    else if (value.TryGetDouble(out double d))
                                        cells[rowIndex, col].PutValue(d);
                                    break;
                                case JsonValueKind.True:
                                case JsonValueKind.False:
                                    cells[rowIndex, col].PutValue(value.GetBoolean());
                                    break;
                                case JsonValueKind.Null:
                                    cells[rowIndex, col].PutValue(string.Empty);
                                    break;
                                default:
                                    // For complex types, store the raw JSON text
                                    cells[rowIndex, col].PutValue(value.GetRawText());
                                    break;
                            }
                        }
                        else
                        {
                            // Property missing in this object – leave cell empty
                            cells[rowIndex, col].PutValue(string.Empty);
                        }
                    }
                    rowIndex++;
                }

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(csvPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // 5. Save workbook as CSV with UTF‑8 encoding
                TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.Csv)
                {
                    Encoding = Encoding.UTF8,
                    Separator = ',' // standard comma separator
                };

                workbook.Save(csvPath, saveOptions);
                Console.WriteLine($"Successfully converted \"{jsonPath}\" to \"{csvPath}\" with UTF‑8 encoding.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
