// Title: Batch generate timestamped Excel workbooks from JSON files using Aspose.Cells smart markers in C#
// Common Searches: C# read a folder of JSON files and fill an Excel template using Aspose.Cells | Save Aspose.Cells workbook with a unique timestamp after smart‑marker processing | How to turn a JSON array into a DataTable for WorkbookDesigner in .NET | Automate batch creation of Excel reports from multiple JSON inputs with Aspose | Using Aspose.Cells smart markers to map DataTable rows to Excel rows in C#
// Tags: WorkbookDesigner JSON data source Aspose.Cells | populate Excel template from DataTable C# | generate timestamped Excel filenames Aspose | batch process JSON files to Excel .NET | convert JSON array to DataTable for Aspose

using System;
using System.IO;
using System.Data;
using System.Collections.Generic;
using System.Text.Json;
using Aspose.Cells;

namespace JsonToExcelWorkflow
{
    // The C# program scans a folder for JSON files, converts each JSON array into a DataTable, loads an Excel template, assigns the DataTable as the data source for WorkbookDesigner smart markers, processes the template, and saves the populated workbook to an output directory with a filename that combines the original JSON name and a high‑precision timestamp.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths - adjust as needed
            string jsonFolder = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "JsonInputs");
            string templatePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Template.xlsx");
            string outputFolder = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Outputs");

            // Ensure output directory exists
            Directory.CreateDirectory(outputFolder);

            // Validate template existence
            if (!File.Exists(templatePath))
            {
                Console.WriteLine($"Template file not found at: {templatePath}");
                return;
            }

            // Process each JSON file in the input folder
            string[] jsonFiles = Directory.GetFiles(jsonFolder, "*.json");
            if (jsonFiles.Length == 0)
            {
                Console.WriteLine($"No JSON files found in folder: {jsonFolder}");
                return;
            }

            foreach (string jsonFile in jsonFiles)
            {
                try
                {
                    Console.WriteLine($"Processing file: {Path.GetFileName(jsonFile)}");

                    // Read JSON content
                    string jsonContent = File.ReadAllText(jsonFile);

                    // Convert JSON to DataTable (assumes JSON is an array of objects)
                    DataTable dataTable = ConvertJsonToDataTable(jsonContent, "Data");

                    // Load template workbook
                    WorkbookDesigner designer = new WorkbookDesigner();
                    designer.Workbook = new Workbook(templatePath);

                    // Set data source - using the table name as smart marker prefix
                    designer.SetDataSource(dataTable);

                    // Process smart markers in the template
                    designer.Process();

                    // Build output file name with timestamp
                    string timestamp = DateTime.Now.ToString("yyyyMMdd_HHmmssfff");
                    string outputFileName = $"{Path.GetFileNameWithoutExtension(jsonFile)}_{timestamp}.xlsx";
                    string outputPath = Path.Combine(outputFolder, outputFileName);

                    // Save the populated workbook
                    designer.Workbook.Save(outputPath, SaveFormat.Xlsx);

                    Console.WriteLine($"Saved workbook to: {outputPath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing file '{jsonFile}': {ex.Message}");
                }
            }

            Console.WriteLine("Workflow completed.");
        }

        /// <param name="json">The JSON string.</param>
        /// <param name="tableName">Name for the resulting DataTable.</param>
        /// <returns>A DataTable populated with the JSON data.</returns>
        private static DataTable ConvertJsonToDataTable(string json, string tableName)
        {
            DataTable table = new DataTable(tableName);

            using (JsonDocument doc = JsonDocument.Parse(json))
            {
                if (doc.RootElement.ValueKind != JsonValueKind.Array)
                    throw new InvalidOperationException("Root JSON element must be an array.");

                bool columnsDefined = false;

                foreach (JsonElement element in doc.RootElement.EnumerateArray())
                {
                    if (element.ValueKind != JsonValueKind.Object)
                        continue; // Skip non-object entries

                    if (!columnsDefined)
                    {
                        // Define columns based on the first object's properties
                        foreach (JsonProperty prop in element.EnumerateObject())
                        {
                            // Use string type for simplicity; Aspose.Cells will handle conversion
                            table.Columns.Add(prop.Name, typeof(string));
                        }
                        columnsDefined = true;
                    }

                    DataRow row = table.NewRow();
                    foreach (JsonProperty prop in element.EnumerateObject())
                    {
                        // Store the raw JSON string representation of the value
                        row[prop.Name] = prop.Value.GetRawText().Trim('\"');
                    }
                    table.Rows.Add(row);
                }
            }

            return table;
        }
    }
}
