using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using System.Text.RegularExpressions;
using Aspose.Cells;
using Aspose.Cells.Utility;

class Program
{
    static void Main()
    {
        try
        {
            // -------------------- 1. Define JSON and its schema --------------------
            string json = @"{
                ""Name"": ""John Doe"",
                ""Age"": 30,
                ""Email"": ""john.doe@example.com"",
                ""IsActive"": true,
                ""JoinDate"": ""2023-05-15""
            }";

            string schemaJson = @"{
                ""type"": ""object"",
                ""properties"": {
                    ""Name"":    { ""type"": ""string"" },
                    ""Age"":     { ""type"": ""integer"" },
                    ""Email"":   { ""type"": ""string"", ""format"": ""email"" },
                    ""IsActive"":{ ""type"": ""boolean"" },
                    ""JoinDate"":{ ""type"": ""string"", ""format"": ""date"" }
                },
                ""required"": [ ""Name"", ""Age"", ""Email"", ""IsActive"", ""JoinDate"" ],
                ""additionalProperties"": false
            }";

            // -------------------- 2. Validate JSON against the schema --------------------
            bool isValid = ValidateJson(json, schemaJson, out IList<string> validationErrors);
            Console.WriteLine($"JSON validation result: {(isValid ? "Valid" : "Invalid")}");

            if (!isValid)
            {
                Console.WriteLine("Validation errors:");
                foreach (var err in validationErrors)
                    Console.WriteLine($"- {err}");
                // Since validation failed we stop further processing.
                return;
            }

            // -------------------- 3. Import the validated JSON into an Excel workbook --------------------
            // Create a new workbook.
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Configure import options.
            JsonLayoutOptions options = new JsonLayoutOptions
            {
                ArrayAsTable = true,               // Treat arrays as tables.
                ConvertNumericOrDate = true,       // Convert numbers/dates automatically.
                DateFormat = "yyyy-MM-dd",         // Expected date format.
                IgnoreNull = false,                // Keep null values (if any).
                IgnoreTitle = true                 // Skip title rows for a cleaner sheet.
            };

            // Import JSON data starting at cell A1 (row 0, column 0).
            JsonUtility.ImportData(json, sheet.Cells, 0, 0, options);

            // Save the workbook to disk.
            string outputPath = "ImportedJson.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"JSON successfully imported to Excel file: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Unexpected error: {ex.Message}");
        }
    }

    /// <summary>
    /// Validates a JSON string against a JSON Schema (basic validation).
    /// </summary>
    /// <param name="json">The JSON document to validate.</param>
    /// <param name="schemaJson">The JSON Schema definition.</param>
    /// <param name="errorMessages">Collected validation error messages.</param>
    /// <returns>True if the JSON conforms to the schema; otherwise false.</returns>
    static bool ValidateJson(string json, string schemaJson, out IList<string> errorMessages)
    {
        errorMessages = new List<string>();
        try
        {
            using JsonDocument schemaDoc = JsonDocument.Parse(schemaJson);
            using JsonDocument jsonDoc = JsonDocument.Parse(json);

            // Extract required property names.
            var required = new HashSet<string>();
            if (schemaDoc.RootElement.TryGetProperty("required", out JsonElement requiredElem) &&
                requiredElem.ValueKind == JsonValueKind.Array)
            {
                foreach (var item in requiredElem.EnumerateArray())
                {
                    if (item.ValueKind == JsonValueKind.String)
                        required.Add(item.GetString());
                }
            }

            // Extract property definitions.
            var properties = new Dictionary<string, (string type, string format)>();
            if (schemaDoc.RootElement.TryGetProperty("properties", out JsonElement propsElem) &&
                propsElem.ValueKind == JsonValueKind.Object)
            {
                foreach (var prop in propsElem.EnumerateObject())
                {
                    string type = null;
                    string format = null;
                    if (prop.Value.TryGetProperty("type", out JsonElement typeElem) && typeElem.ValueKind == JsonValueKind.String)
                        type = typeElem.GetString();
                    if (prop.Value.TryGetProperty("format", out JsonElement formatElem) && formatElem.ValueKind == JsonValueKind.String)
                        format = formatElem.GetString();

                    properties[prop.Name] = (type, format);
                }
            }

            // Validate each required property.
            foreach (var req in required)
            {
                if (!jsonDoc.RootElement.TryGetProperty(req, out JsonElement value))
                {
                    errorMessages.Add($"Missing required property: {req}");
                    continue;
                }

                if (!properties.TryGetValue(req, out var def))
                {
                    errorMessages.Add($"Schema does not define property: {req}");
                    continue;
                }

                // Type validation.
                bool typeOk = def.type switch
                {
                    "string" => value.ValueKind == JsonValueKind.String,
                    "integer" => value.ValueKind == JsonValueKind.Number && value.TryGetInt64(out _),
                    "boolean" => value.ValueKind == JsonValueKind.True || value.ValueKind == JsonValueKind.False,
                    _ => true
                };

                if (!typeOk)
                {
                    errorMessages.Add($"Property '{req}' has invalid type. Expected {def.type}.");
                    continue;
                }

                // Format validation (email, date).
                if (!string.IsNullOrEmpty(def.format))
                {
                    if (def.format == "email")
                    {
                        string email = value.GetString();
                        // Simple email regex.
                        if (!Regex.IsMatch(email, @"^[^@\s]+@[^@\s]+\.[^@\s]+$"))
                            errorMessages.Add($"Property '{req}' is not a valid email.");
                    }
                    else if (def.format == "date")
                    {
                        string dateStr = value.GetString();
                        if (!DateTime.TryParseExact(dateStr, "yyyy-MM-dd", null, System.Globalization.DateTimeStyles.None, out _))
                            errorMessages.Add($"Property '{req}' is not a valid date (expected yyyy-MM-dd).");
                    }
                }
            }

            // AdditionalProperties check.
            if (schemaDoc.RootElement.TryGetProperty("additionalProperties", out JsonElement addPropElem) &&
                addPropElem.ValueKind == JsonValueKind.False)
            {
                foreach (var prop in jsonDoc.RootElement.EnumerateObject())
                {
                    if (!properties.ContainsKey(prop.Name))
                        errorMessages.Add($"Unexpected property '{prop.Name}' not allowed by schema.");
                }
            }

            return errorMessages.Count == 0;
        }
        catch (Exception ex)
        {
            errorMessages.Add($"Exception during validation: {ex.Message}");
            return false;
        }
    }
}