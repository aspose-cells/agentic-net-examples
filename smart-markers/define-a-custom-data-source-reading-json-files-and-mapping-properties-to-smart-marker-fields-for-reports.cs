// Title: Generate an Excel report with Aspose.Cells smart markers using a custom JSON data source in C#
// Common Searches: how to load a JSON file into a custom data source for Aspose.Cells smart markers in C# | binding a list of dictionaries to WorkbookDesigner SetDataSource for Excel report generation | example of using &=$DataSource.Property syntax with JSON data in Aspose.Cells | create Excel workbook with smart markers from JSON array using Aspose.Cells | convert JsonElement values to .NET types for Aspose.Cells data binding
// Tags: custom JSON data source for Aspose.Cells WorkbookDesigner | binding dictionary list to smart markers C# | Excel report generation from JSON using Aspose.Cells | smart marker property mapping &=$DataSource syntax | JsonElement to .NET primitive conversion for Excel export

using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;

namespace AsposeCellsJsonDataSourceDemo
{
    // Custom data source that reads a JSON file and exposes a list of dictionaries.
    // Each dictionary represents a row where the key is the column/property name.
    // The example defines a JsonDataSource class that reads a JSON file containing an array of objects, converts each object into a case‑insensitive dictionary of property names and .NET values, and returns a list of rows. A Workbook is created with smart markers that reference a data source named "DataSource". The JSON rows are loaded, set as the data source on a WorkbookDesigner, processed to replace the markers, and the resulting Excel file is saved as XLSX.
    public class JsonDataSource
    {
        // Loads JSON from a file path. The JSON must represent an array of objects.
        // Example:
        // [
        //   { "Name": "John", "Age": 30, "City": "New York" },
        //   { "Name": "Anna", "Age": 25, "City": "London" }
        // ]
        public List<Dictionary<string, object>> Load(string jsonFilePath)
        {
            if (string.IsNullOrWhiteSpace(jsonFilePath))
                throw new ArgumentException("JSON file path cannot be null or empty.", nameof(jsonFilePath));

            if (!File.Exists(jsonFilePath))
                throw new FileNotFoundException($"JSON file not found: {jsonFilePath}");

            string jsonContent = File.ReadAllText(jsonFilePath);
            // Deserialize to a JsonElement first to handle unknown structures.
            JsonElement root = JsonSerializer.Deserialize<JsonElement>(jsonContent);

            if (root.ValueKind != JsonValueKind.Array)
                throw new InvalidDataException("Root JSON element must be an array of objects.");

            var rows = new List<Dictionary<string, object>>();

            foreach (JsonElement element in root.EnumerateArray())
            {
                if (element.ValueKind != JsonValueKind.Object)
                    throw new InvalidDataException("Each array element must be a JSON object.");

                var dict = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
                foreach (JsonProperty prop in element.EnumerateObject())
                {
                    // Convert JsonElement to .NET primitive where possible.
                    object value = ConvertJsonElement(prop.Value);
                    dict[prop.Name] = value;
                }
                rows.Add(dict);
            }

            return rows;
        }

        private object ConvertJsonElement(JsonElement element)
        {
            switch (element.ValueKind)
            {
                case JsonValueKind.String:
                    return element.GetString();
                case JsonValueKind.Number:
                    if (element.TryGetInt64(out long l))
                        return l;
                    if (element.TryGetDouble(out double d))
                        return d;
                    return element.GetDecimal();
                case JsonValueKind.True:
                case JsonValueKind.False:
                    return element.GetBoolean();
                case JsonValueKind.Null:
                    return null;
                case JsonValueKind.Object:
                case JsonValueKind.Array:
                    // For complex types, return the raw JSON string.
                    return element.GetRawText();
                default:
                    return element.GetRawText();
            }
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Paths (adjust if needed)
            string jsonFilePath = "data.json";          // Input JSON file
            string templateFilePath = "template.xlsx"; // Optional pre‑created template (not required)
            string outputFilePath = "Report_Output.xlsx";

            try
            {
                // -------------------------------------------------
                // 1. Prepare a workbook with smart markers.
                // -------------------------------------------------
                Workbook workbook = new Workbook();

                // Create a simple worksheet with smart markers that match JSON property names.
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Report";

                // Header row
                sheet.Cells["A1"].PutValue("Name");
                sheet.Cells["B1"].PutValue("Age");
                sheet.Cells["C1"].PutValue("City");

                // Smart marker row – the ampersand (&) indicates a smart marker.
                // The syntax &=$DataSource.Property maps to a property of the data source named "DataSource".
                sheet.Cells["A2"].PutValue("&=$DataSource.Name");
                sheet.Cells["B2"].PutValue("&=$DataSource.Age");
                sheet.Cells["C2"].PutValue("&=$DataSource.City");

                // -------------------------------------------------
                // 2. Load JSON data using the custom data source.
                // -------------------------------------------------
                var jsonSource = new JsonDataSource();
                List<Dictionary<string, object>> dataRows = jsonSource.Load(jsonFilePath);

                if (dataRows.Count == 0)
                {
                    Console.WriteLine("No data rows were loaded from the JSON file.");
                    return;
                }

                // -------------------------------------------------
                // 3. Bind the data to the WorkbookDesigner.
                // -------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(workbook);

                // The name "DataSource" must match the name used in the smart markers.
                designer.SetDataSource("DataSource", dataRows);

                // -------------------------------------------------
                // 4. Process smart markers.
                // -------------------------------------------------
                designer.Process();

                // -------------------------------------------------
                // 5. Save the result.
                // -------------------------------------------------
                workbook.Save(outputFilePath, SaveFormat.Xlsx);
                Console.WriteLine($"Report generated successfully: {Path.GetFullPath(outputFilePath)}");
            }
            catch (Exception ex)
            {
                // Do not hide failures – output full details.
                Console.WriteLine("An error occurred while generating the report:");
                Console.WriteLine(ex.GetType().FullName);
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
