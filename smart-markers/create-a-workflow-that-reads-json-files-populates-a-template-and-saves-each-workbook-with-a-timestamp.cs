// Title: C# example: batch generate timestamped Excel workbooks from JSON files using Aspose.Cells smart markers
// Common Searches: how to batch convert JSON files to Excel workbooks with timestamps using Aspose.Cells in C# | Aspose.Cells smart markers populate template from JSON array C# example | C# code to read multiple JSON files and create Excel files with date‑time suffix | convert JSON array to DataTable for use with Aspose.Cells WorkbookDesigner | save Aspose.Cells workbook with high‑resolution timestamp in filename | process a folder of JSON data and generate Excel reports using Aspose.Cells
// Tags: batch JSON to Excel using Aspose.Cells smart markers | timestamped workbook naming C# Aspose.Cells | JSON array to DataTable conversion for Excel | populate Excel template from DataTable Aspose.Cells | process multiple JSON files with WorkbookDesigner

using System;
using System.IO;
using System.Data;
using System.Text.Json;
using System.Collections.Generic;
using Aspose.Cells;

// This C# sample scans a designated folder for *.json files, parses each file assuming a root JSON array, converts the array into a DataTable, loads a predefined Excel template, applies the DataTable to the template via WorkbookDesigner smart markers, and saves each populated workbook to an output directory with a filename that combines the original JSON name and a high‑resolution timestamp.
class Program
{
    static void Main(string[] args)
    {
        // Paths – adjust as needed
        string templatePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Template.xlsx");
        string jsonFolder   = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "JsonData");
        string outputFolder = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Output");

        // Validate existence of required directories/files
        if (!File.Exists(templatePath))
        {
            Console.Error.WriteLine($"Template file not found: {templatePath}");
            return;
        }

        if (!Directory.Exists(jsonFolder))
        {
            Console.Error.WriteLine($"JSON folder not found: {jsonFolder}");
            return;
        }

        Directory.CreateDirectory(outputFolder);

        // Process each JSON file in the folder
        string[] jsonFiles = Directory.GetFiles(jsonFolder, "*.json");
        if (jsonFiles.Length == 0)
        {
            Console.WriteLine("No JSON files found to process.");
            return;
        }

        foreach (string jsonFile in jsonFiles)
        {
            try
            {
                Console.WriteLine($"Processing: {Path.GetFileName(jsonFile)}");

                // Read JSON content
                string jsonContent = File.ReadAllText(jsonFile);
                if (string.IsNullOrWhiteSpace(jsonContent))
                {
                    Console.Error.WriteLine($"Empty JSON file: {jsonFile}");
                    continue;
                }

                // Parse JSON – expecting an array of objects
                JsonDocument doc = JsonDocument.Parse(jsonContent);
                if (doc.RootElement.ValueKind != JsonValueKind.Array)
                {
                    Console.Error.WriteLine($"JSON root is not an array in file: {jsonFile}");
                    continue;
                }

                // Convert JSON array to DataTable
                DataTable dataTable = ConvertJsonArrayToDataTable(doc.RootElement, "Data");

                // Load template workbook
                Workbook templateWorkbook = new Workbook(templatePath);

                // Use WorkbookDesigner to populate smart markers
                WorkbookDesigner designer = new WorkbookDesigner
                {
                    Workbook = templateWorkbook
                };
                designer.SetDataSource(dataTable);
                designer.Process();

                // Build output file name with timestamp
                string timestamp = DateTime.Now.ToString("yyyyMMdd_HHmmssfff");
                string outputFileName = $"{Path.GetFileNameWithoutExtension(jsonFile)}_{timestamp}.xlsx";
                string outputPath = Path.Combine(outputFolder, outputFileName);

                // Save the populated workbook
                designer.Workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Saved workbook: {outputFileName}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error processing file '{jsonFile}': {ex.Message}");
            }
        }

        Console.WriteLine("Processing completed.");
    }

    /// <param name="arrayElement">JsonElement of kind Array.</param>
    /// <param name="tableName">Name of the resulting DataTable.</param>
    /// <returns>Populated DataTable.</returns>
    private static DataTable ConvertJsonArrayToDataTable(JsonElement arrayElement, string tableName)
    {
        DataTable table = new DataTable(tableName);
        bool columnsDefined = false;

        foreach (JsonElement item in arrayElement.EnumerateArray())
        {
            if (item.ValueKind != JsonValueKind.Object)
                continue; // Skip non‑object entries

            if (!columnsDefined)
            {
                // Define columns based on the first object's properties
                foreach (JsonProperty prop in item.EnumerateObject())
                {
                    // Use string type for simplicity; Aspose.Cells can handle conversion later
                    table.Columns.Add(prop.Name, typeof(string));
                }
                columnsDefined = true;
            }

            DataRow row = table.NewRow();
            foreach (JsonProperty prop in item.EnumerateObject())
            {
                // Store the raw JSON string representation of the value
                row[prop.Name] = prop.Value.GetRawText().Trim('\"');
            }
            table.Rows.Add(row);
        }

        return table;
    }
}
