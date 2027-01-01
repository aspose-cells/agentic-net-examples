// Title: Import multiple JSON tables into separate Excel worksheets with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells import each object in a JSON array as a separate worksheet | How to use JsonUtility to create multiple sheets from a JSON file in .NET | Map JSON tables to individual Excel worksheets with Aspose.Cells JsonLayoutOptions | Read a JSON file containing several tables and generate an Excel workbook using Aspose.Cells | Clean invalid characters from JSON TableName when naming Excel sheets in C# | Save workbook after importing JSON tables with Aspose.Cells .NET
// Tags: Aspose.Cells JsonUtility multiple table import | C# convert JSON array to individual Excel sheets | JsonLayoutOptions ArrayAsTable usage Aspose.Cells | sanitize worksheet name from JSON property C# | export JSON tables to Excel workbook Aspose.Cells

using System;
using System.IO;
using System.Text.Json;
using Aspose.Cells;
using Aspose.Cells.Utility;

// The example reads a JSON file that holds an array of table objects, derives a valid worksheet name from each object's TableName, extracts the Data array (or the whole object), and uses Aspose.Cells' JsonUtility with JsonLayoutOptions (ArrayAsTable, ConvertNumericOrDate, IgnoreTitle) to import each table into its own worksheet. Finally, the workbook is saved as an Excel file.
class Program
{
    static void Main(string[] args)
    {
        // Path to the JSON file that contains an array of tables.
        // Example content:
        // [
        //   { "TableName": "Employees", "Data": [ { "Name": "John", "Age": 30 }, { "Name": "Jane", "Age": 25 } ] },
        //   { "TableName": "Products",  "Data": [ { "Product": "Laptop", "Price": 999.99 }, { "Product": "Phone", "Price": 599.99 } ] }
        // ]
        string jsonFilePath = "tables.json";

        if (!File.Exists(jsonFilePath))
        {
            Console.WriteLine($"Error: JSON file not found at path \"{jsonFilePath}\".");
            return;
        }

        string jsonContent;
        try
        {
            jsonContent = File.ReadAllText(jsonFilePath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error reading JSON file: {ex.Message}");
            return;
        }

        JsonDocument document;
        try
        {
            document = JsonDocument.Parse(jsonContent);
        }
        catch (JsonException ex)
        {
            Console.WriteLine($"Invalid JSON format: {ex.Message}");
            return;
        }

        if (document.RootElement.ValueKind != JsonValueKind.Array)
        {
            Console.WriteLine("Error: Root element of the JSON must be an array representing multiple tables.");
            return;
        }

        // Create a new workbook. We'll remove the default sheet and add one per table.
        Workbook workbook = new Workbook();
        workbook.Worksheets.Clear();

        int tableIndex = 0;
        foreach (JsonElement tableElement in document.RootElement.EnumerateArray())
        {
            // Determine worksheet name.
            string sheetName = $"Sheet{tableIndex + 1}";
            if (tableElement.TryGetProperty("TableName", out JsonElement nameProp) &&
                nameProp.ValueKind == JsonValueKind.String)
            {
                sheetName = MakeValidSheetName(nameProp.GetString());
            }

            // The JSON that will be imported. Aspose's JsonUtility can handle an object or an array.
            // If the element contains a "Data" property that holds the actual table array, use that.
            string importJson;
            if (tableElement.TryGetProperty("Data", out JsonElement dataProp))
            {
                importJson = dataProp.GetRawText();
            }
            else
            {
                // Fallback: import the whole element.
                importJson = tableElement.GetRawText();
            }

            // Add a new worksheet.
            Worksheet ws = workbook.Worksheets.Add(sheetName);

            // Configure import options.
            JsonLayoutOptions options = new JsonLayoutOptions
            {
                ArrayAsTable = true,          // Treat JSON arrays as tables.
                ConvertNumericOrDate = true,  // Convert numbers and dates automatically.
                IgnoreTitle = false           // Keep titles (property names) as header rows.
            };

            try
            {
                // Import JSON data starting at cell A1 (row 0, column 0).
                JsonUtility.ImportData(importJson, ws.Cells, 0, 0, options);
                Console.WriteLine($"Successfully imported table into worksheet \"{sheetName}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to import JSON into worksheet \"{sheetName}\": {ex.Message}");
            }

            tableIndex++;
        }

        // Save the workbook.
        string outputPath = "MultipleTables.xlsx";
        try
        {
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving workbook: {ex.Message}");
        }
    }

    static string MakeValidSheetName(string name)
    {
        if (string.IsNullOrWhiteSpace(name))
            return "Sheet";

        // Remove characters not allowed in sheet names.
        char[] invalidChars = { ':', '\\', '/', '?', '*', '[', ']' };
        foreach (char c in invalidChars)
        {
            name = name.Replace(c, '_');
        }

        // Trim to maximum length of 31 characters.
        if (name.Length > 31)
            name = name.Substring(0, 31);

        return name;
    }
}
