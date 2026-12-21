// Title: Import a JSON array into a named range of an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# import JSON array into worksheet and define a named range | Read a two‑dimensional JSON file and map it to Excel cells with Aspose.Cells | Programmatically create a named range from JSON data in a .NET workbook | Convert JSON array to Excel range using System.Text.Json and Aspose.Cells | Save an Excel workbook after populating a named range from a JSON file in C#
// Tags: Aspose.Cells import JSON array to cells | Aspose.Cells create named range programmatically | System.Text.Json Excel data conversion | C# populate worksheet from JSON file | Aspose.Cells save workbook as xlsx

using System;
using System.IO;
using System.Text.Json;
using Aspose.Cells;

namespace AsposeCellsJsonImport
{
    // Alias to avoid ambiguity with System.Range
    using AsposeRange = Aspose.Cells.Range;

    // The example reads a JSON file containing a two‑dimensional array, converts each element to the appropriate .NET type, writes the values into the first worksheet, creates a named range that covers the populated area, and saves the workbook as an XLSX file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            const string jsonFilePath = "data.json";

            if (!File.Exists(jsonFilePath))
            {
                Console.WriteLine($"Error: JSON file not found at '{jsonFilePath}'.");
                return;
            }

            try
            {
                // Read and parse the JSON array.
                string jsonContent = File.ReadAllText(jsonFilePath);
                JsonElement root = JsonSerializer.Deserialize<JsonElement>(jsonContent);

                if (root.ValueKind != JsonValueKind.Array)
                {
                    Console.WriteLine("Error: Root element of JSON must be an array.");
                    return;
                }

                // Determine row and column counts.
                int rowCount = 0;
                int columnCount = 0;

                foreach (JsonElement row in root.EnumerateArray())
                {
                    if (row.ValueKind != JsonValueKind.Array)
                    {
                        Console.WriteLine("Error: Each row in the JSON array must itself be an array.");
                        return;
                    }

                    int currentColumns = 0;
                    foreach (JsonElement _ in row.EnumerateArray())
                        currentColumns++;

                    columnCount = Math.Max(columnCount, currentColumns);
                    rowCount++;
                }

                if (rowCount == 0 || columnCount == 0)
                {
                    Console.WriteLine("Error: JSON array is empty.");
                    return;
                }

                // Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Populate cells with the JSON data.
                int r = 0;
                foreach (JsonElement row in root.EnumerateArray())
                {
                    int c = 0;
                    foreach (JsonElement cellValue in row.EnumerateArray())
                    {
                        object value = cellValue.ValueKind switch
                        {
                            JsonValueKind.String => cellValue.GetString(),
                            JsonValueKind.Number => cellValue.TryGetInt64(out long l) ? (object)l :
                                                     cellValue.TryGetDouble(out double d) ? (object)d :
                                                     (object)cellValue.GetDecimal(),
                            JsonValueKind.True => true,
                            JsonValueKind.False => false,
                            JsonValueKind.Null => null,
                            _ => cellValue.GetRawText()
                        };

                        cells[r, c].PutValue(value);
                        c++;
                    }
                    r++;
                }

                // Create a named range that covers the populated area.
                AsposeRange dataRange = cells.CreateRange(0, 0, rowCount, columnCount);
                dataRange.Name = "ImportedJsonData";

                // Save the workbook.
                const string outputPath = "ImportedJsonData.xlsx";
                try
                {
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Successfully imported JSON data into range '{dataRange.Name}'.");
                    Console.WriteLine($"Workbook saved to '{outputPath}'.");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine($"Error saving workbook: {saveEx.Message}");
                }
            }
            catch (JsonException jsonEx)
            {
                Console.WriteLine($"JSON parsing error: {jsonEx.Message}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}
