using System;
using System.IO;
using System.Text.Json;
using Aspose.Cells;
using Aspose.Cells.Json;

class Program
{
    static void Main(string[] args)
    {
        const string inputPath = "input.xlsx";
        const string jsonOutputPath = "output.json";

        // Verify that the input Excel file exists.
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file '{inputPath}' does not exist.");
            return;
        }

        try
        {
            // Load the workbook.
            Workbook workbook = new Workbook(inputPath);

            // Use the first worksheet.
            Worksheet sheet = workbook.Worksheets[0];

            // Determine the number of rows that contain data (zero‑based index + 1).
            int dataRowCount = sheet.Cells.MaxDataRow + 1;
            Console.WriteLine($"Original worksheet data rows: {dataRowCount}");

            // Create a range that covers all used cells.
            int lastColumn = sheet.Cells.MaxDataColumn;
            var usedRange = sheet.Cells.CreateRange(0, 0, dataRowCount, lastColumn + 1);

            // Configure JSON export options.
            JsonSaveOptions jsonOptions = new JsonSaveOptions
            {
                // ExportColumnHeaders is true by default; property omitted for compatibility.
            };

            // Export the range to a JSON string.
            string jsonString = usedRange.ToJson(jsonOptions);

            // Write JSON to a file.
            File.WriteAllText(jsonOutputPath, jsonString);
            Console.WriteLine($"JSON exported to '{jsonOutputPath}'.");

            // Parse the JSON to count rows.
            try
            {
                using JsonDocument doc = JsonDocument.Parse(jsonString);
                JsonElement root = doc.RootElement;

                if (!root.TryGetProperty("rows", out JsonElement rowsElement) ||
                    rowsElement.ValueKind != JsonValueKind.Array)
                {
                    Console.WriteLine("Error: JSON does not contain a 'rows' array.");
                    return;
                }

                int jsonRowCount = rowsElement.GetArrayLength();
                Console.WriteLine($"Rows found in exported JSON: {jsonRowCount}");

                // Validate row counts.
                if (jsonRowCount == dataRowCount)
                    Console.WriteLine("Validation succeeded: Row counts match.");
                else
                    Console.WriteLine($"Validation failed: Worksheet has {dataRowCount} rows, but JSON contains {jsonRowCount} rows.");
            }
            catch (JsonException jsonEx)
            {
                Console.WriteLine($"JSON parsing error: {jsonEx.Message}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Unexpected error: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }
}