// Title: Export Excel custom document properties to a formatted JSON file using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# read custom document properties and save as JSON | How to list custom properties from an Excel file and export to JSON in .NET | Serialize Excel workbook custom properties to JSON with Aspose.Cells | C# code to extract custom document properties from .xlsx and write JSON file | Export custom properties of an Excel workbook using Aspose.Cells API
// Tags: Aspose.Cells export custom document properties to JSON | C# enumerate Excel custom properties using Aspose.Cells | System.Text.Json serialization of workbook custom properties | Read .xlsx custom document properties with Aspose.Cells .NET | Generate JSON output from Excel custom properties in C#

using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;

namespace ExportCustomPropertiesToJson
{
    // DTO for JSON serialization of a custom property
    // The example loads an Excel workbook with Aspose.Cells, accesses its CustomDocumentProperties collection, iterates each property to capture its name, type, and value (handling nulls), stores the data in a DTO list, serializes the list to indented JSON using System.Text.Json, ensures the output directory exists, and writes the JSON to a user‑specified file.
    public class CustomPropertyInfo
    {
        public string Name { get; set; } = string.Empty;
        public string Type { get; set; } = string.Empty;
        public object Value { get; set; } = new object();
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: ExportCustomPropertiesToJson <input-workbook-path> [output-json-path]");
                return;
            }

            string workbookPath = args[0];
            string outputJsonPath = args.Length > 1 ? args[1] : "custom_properties.json";

            // Verify that the workbook file exists
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);

                // Retrieve the collection of custom document properties
                var customProps = workbook.CustomDocumentProperties;

                // Prepare a list to hold serializable property information
                List<CustomPropertyInfo> propList = new List<CustomPropertyInfo>();

                // Enumerate each custom property
                foreach (var prop in customProps)
                {
                    // Some properties may have null values; handle gracefully
                    object value = prop.Value;
                    string typeName = prop.Type.ToString(); // DocumentPropertyType enum

                    propList.Add(new CustomPropertyInfo
                    {
                        Name = prop.Name,
                        Type = typeName,
                        Value = value ?? string.Empty
                    });
                }

                // Serialize the list to JSON with indentation for readability
                JsonSerializerOptions jsonOptions = new JsonSerializerOptions
                {
                    WriteIndented = true
                };

                string jsonOutput = JsonSerializer.Serialize(propList, jsonOptions);

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputJsonPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Write JSON to the specified output file
                File.WriteAllText(outputJsonPath, jsonOutput);

                Console.WriteLine($"Successfully exported {propList.Count} custom properties to \"{outputJsonPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
