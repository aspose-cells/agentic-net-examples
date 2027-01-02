using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Utility;
using System.Text.Json;

namespace JsonSchemaValidationDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the JSON data file and the JSON schema file.
            // Adjust these paths as needed for your environment.
            string jsonFilePath = "data.json";
            string schemaFilePath = "schema.json";

            // Verify that the input files exist.
            if (!File.Exists(jsonFilePath))
            {
                Console.WriteLine($"Error: JSON data file not found at '{jsonFilePath}'.");
                return;
            }

            if (!File.Exists(schemaFilePath))
            {
                Console.WriteLine($"Error: JSON schema file not found at '{schemaFilePath}'.");
                return;
            }

            try
            {
                // Load JSON content.
                string jsonContent = File.ReadAllText(jsonFilePath);
                // Load JSON schema content (not used for validation in this simplified example).
                string schemaContent = File.ReadAllText(schemaFilePath);

                // Validate that the JSON is well‑formed.
                try
                {
                    JsonDocument.Parse(jsonContent);
                }
                catch (JsonException je)
                {
                    Console.WriteLine($"JSON parsing error: {je.Message}");
                    return;
                }

                Console.WriteLine("JSON parsing succeeded.");

                // Create a new workbook.
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Configure JsonLayoutOptions for import.
                JsonLayoutOptions importOptions = new JsonLayoutOptions
                {
                    ArrayAsTable = true,
                    ConvertNumericOrDate = true,
                    IgnoreNull = true,
                    IgnoreTitle = false
                };

                // Import the JSON data into the worksheet starting at cell A1 (row 0, column 0).
                JsonUtility.ImportData(jsonContent, worksheet.Cells, 0, 0, importOptions);

                // Save the workbook to an output file.
                string outputPath = "ImportedData.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"JSON data imported successfully and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}