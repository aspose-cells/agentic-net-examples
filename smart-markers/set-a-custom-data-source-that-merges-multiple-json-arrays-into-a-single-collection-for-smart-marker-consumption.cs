// Title: Merge multiple JSON arrays and bind the combined data to Aspose.Cells smart markers with C# WorkbookDesigner
// Common Searches: c# merge two json files into one array for Aspose.Cells smart markers | using Aspose.Cells WorkbookDesigner SetJsonDataSource with merged json data | how to combine multiple json arrays and populate Excel smart markers in .NET | read multiple json files, merge them, and bind to smart markers using Aspose.Cells | example of merging json arrays and setting json data source for smart markers in C#
// Tags: merge json arrays Aspose.Cells | setjsondatasource merged json c# | smart markers json data binding | workbookdesigner json source .net | excel smart markers multiple json files

using System;
using System.IO;
using System.Text.Json;
using System.Text.Json.Nodes;
using Aspose.Cells;

namespace AsposeCellsJsonMergeExample
{
    // The example reads two JSON files containing arrays, merges them into a single JsonArray, converts the merged array to a JSON string, and uses WorkbookDesigner.SetJsonDataSource to bind the combined data to smart markers in an Excel workbook, then processes and saves the result.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Paths to the JSON files that contain arrays.
                string jsonFilePath1 = "data1.json";
                string jsonFilePath2 = "data2.json";

                // Validate input files.
                if (!File.Exists(jsonFilePath1) || !File.Exists(jsonFilePath2))
                {
                    Console.WriteLine("One or both JSON input files are missing.");
                    return;
                }

                // Read the JSON content.
                string jsonContent1 = File.ReadAllText(jsonFilePath1);
                string jsonContent2 = File.ReadAllText(jsonFilePath2);

                // Parse each JSON string as a JsonArray.
                JsonArray? array1 = ParseJsonArray(jsonContent1);
                JsonArray? array2 = ParseJsonArray(jsonContent2);

                if (array1 == null || array2 == null)
                {
                    Console.WriteLine("Failed to parse one of the JSON arrays.");
                    return;
                }

                // Merge the two arrays into a single collection.
                JsonArray mergedArray = new JsonArray();

                foreach (JsonNode? node in array1)
                {
                    if (node != null)
                        mergedArray.Add(node);
                }

                foreach (JsonNode? node in array2)
                {
                    if (node != null)
                        mergedArray.Add(node);
                }

                // Serialize the merged array back to a JSON string.
                string mergedJson = mergedArray.ToJsonString(new JsonSerializerOptions { WriteIndented = false });

                // ------------------------------------------------------------
                // Create a workbook template with smart markers.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header row.
                cells["A1"].PutValue("Name");
                cells["B1"].PutValue("Age");

                // Smart marker rows – the marker name must match the JSON table name.
                // The marker syntax for JSON data source is: &=TableName.ColumnName
                cells["A2"].PutValue("&=Employees.Name");
                cells["B2"].PutValue("&=Employees.Age");

                // ------------------------------------------------------------
                // Bind the merged JSON as a data source.
                // ------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner
                {
                    Workbook = workbook
                };

                // The first parameter is the table name used in the smart markers.
                // The second parameter is the JSON string representing an array of objects.
                designer.SetJsonDataSource("Employees", mergedJson);

                // Process the smart markers.
                designer.Process();

                // Save the result.
                string outputPath = "MergedJsonSmartMarkersOutput.xlsx";
                designer.Workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook generated successfully: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }

        private static JsonArray? ParseJsonArray(string json)
        {
            try
            {
                JsonNode? root = JsonNode.Parse(json);
                if (root is JsonArray arr)
                {
                    return arr;
                }

                // If the root is an object, try to find the first array property.
                if (root is JsonObject obj)
                {
                    foreach (var kvp in obj)
                    {
                        if (kvp.Value is JsonArray innerArr)
                        {
                            return innerArr;
                        }
                    }
                }

                Console.WriteLine("The provided JSON does not represent an array.");
                return null;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"JSON parsing error: {ex.Message}");
                return null;
            }
        }
    }
}
