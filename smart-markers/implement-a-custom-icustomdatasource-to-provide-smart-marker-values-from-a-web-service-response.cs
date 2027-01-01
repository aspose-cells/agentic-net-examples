// Title: Use Aspose.Cells WorkbookDesigner with a custom ICustomDataSource to populate smart markers from a JSON web service in C#
// Common Searches: how to bind Aspose.Cells smart markers to a DataTable created from a JSON API in C# | C# example of implementing ICustomDataSource for Aspose.Cells list smart markers | populate Excel smart markers using WorkbookDesigner with data from a web service | convert JSON array to DataTable for Aspose.Cells smart marker processing in C# | Aspose.Cells ICustomDataSource usage with HttpClient JSON response C#
// Tags: Aspose.Cells WorkbookDesigner data binding | list smart markers from JSON | C# JSON to DataTable conversion for Excel | populate Excel template with web API data using Aspose.Cells

using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Net.Http;
using System.Text.Json;
using Aspose.Cells;

namespace AsposeCellsCustomDataSourceDemo
{
    // The sample creates or loads an Excel template, adds list‑type smart markers, retrieves a JSON array from a web service, converts the JSON into a DataTable, sets the DataTable as the data source for WorkbookDesigner, processes the smart markers, and saves the populated workbook.
    class Program
    {
        static void Main(string[] args)
        {
            const string templatePath = "Template.xlsx";
            const string outputPath = "Result.xlsx";

            // Ensure a template workbook exists
            if (!File.Exists(templatePath))
            {
                try
                {
                    CreateTemplateWorkbook(templatePath);
                    Console.WriteLine($"Created template workbook at '{templatePath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create template workbook: {ex.Message}");
                    return;
                }
            }

            // Load the workbook safely
            Workbook workbook;
            try
            {
                workbook = new Workbook(templatePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook '{templatePath}': {ex.Message}");
                return;
            }

            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Insert smart markers (list markers)
            cells["A2"].PutValue("&=$Name");
            cells["B2"].PutValue("&=$Age");
            cells["C2"].PutValue("&=$Country");

            // Header row (optional)
            cells["A1"].PutValue("Name");
            cells["B1"].PutValue("Age");
            cells["C1"].PutValue("Country");

            // Retrieve data from web service and convert to DataTable
            const string webServiceUrl = "https://mocki.io/v1/0a5c2c5e-1c2b-4d6a-9c5e-2f9b8e6d7a1f";
            DataTable dataTable;
            try
            {
                dataTable = FetchDataAsDataTable(webServiceUrl);
                if (dataTable == null || dataTable.Rows.Count == 0)
                {
                    Console.WriteLine("No data retrieved from the web service.");
                    return;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error fetching data: {ex.Message}");
                return;
            }

            // Set the data source for the designer
            WorkbookDesigner designer = new WorkbookDesigner(workbook);
            designer.SetDataSource(dataTable); // default data source

            // Process smart markers
            try
            {
                designer.Process();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing smart markers: {ex.Message}");
                return;
            }

            // Save the result
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook processed and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }

        // Fetch JSON array from a web service and convert it to a DataTable
        private static DataTable FetchDataAsDataTable(string requestUrl)
        {
            if (string.IsNullOrWhiteSpace(requestUrl))
                throw new ArgumentException("Request URL cannot be null or empty.", nameof(requestUrl));

            try
            {
                using HttpClient client = new HttpClient();
                string json = client.GetStringAsync(requestUrl).Result;

                var options = new JsonSerializerOptions { PropertyNameCaseInsensitive = true };
                var records = JsonSerializer.Deserialize<List<Dictionary<string, object>>>(json, options);
                if (records == null || records.Count == 0)
                    return null;

                DataTable table = new DataTable();

                // Create columns based on keys of the first record
                foreach (var key in records[0].Keys)
                    table.Columns.Add(key, typeof(string));

                // Populate rows
                foreach (var record in records)
                {
                    DataRow row = table.NewRow();
                    foreach (var kvp in record)
                        row[kvp.Key] = kvp.Value?.ToString() ?? string.Empty;
                    table.Rows.Add(row);
                }

                return table;
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException($"Failed to retrieve or parse data from '{requestUrl}'.", ex);
            }
        }

        // Helper method to create a very simple template workbook if none exists.
        private static void CreateTemplateWorkbook(string path)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells c = ws.Cells;

            // Add a title row (optional)
            c["A1"].PutValue("Employee Report");
            ws.Cells.Merge(0, 0, 1, 3);

            // Apply style using GetStyle/SetStyle (Cell.Style is not available)
            var titleStyle = c["A1"].GetStyle();
            titleStyle.HorizontalAlignment = TextAlignmentType.Center;
            titleStyle.Font.Size = 14;
            titleStyle.Font.IsBold = true;
            c["A1"].SetStyle(titleStyle);

            // Save the empty template
            wb.Save(path, SaveFormat.Xlsx);
        }
    }
}
