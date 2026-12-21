// Title: Download JSON via HttpClient, map to objects, and merge into an Excel template using Aspose.Cells smart markers (C#)
// Common Searches: C# Aspose.Cells smart markers populate Excel template with JSON data from a REST endpoint | How to use WorkbookDesigner with a DataSet created from deserialized JSON in Aspose.Cells | Merge web service JSON into an existing .xlsx template using Aspose.Cells in .NET | Load JSON from HttpClient and fill smart markers in an Excel file with Aspose.Cells | Aspose.Cells example for converting a JSON list to a DataSet for smart marker processing
// Tags: Aspose.Cells WorkbookDesigner with JSON data | smart markers Excel template from HttpClient | C# JSON to DataSet conversion for Aspose.Cells | merge REST API response into .xlsx using Aspose.Cells | populate Excel smart markers from deserialized objects

using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Net.Http;
using System.Text.Json;
using System.Threading.Tasks;
using Aspose.Cells;

namespace SmartMarkerJsonMerge
{
    // Data model matching the JSON structure.
    // The sample fetches JSON from a web service using HttpClient, deserializes it into C# objects, converts the collection to a DataSet, loads an Excel template workbook, assigns the DataSet as the data source for WorkbookDesigner, processes the smart markers, and saves the merged workbook as a new .xlsx file.
    public class Customer
    {
        public string Name { get; set; } = string.Empty;
        public int Age { get; set; }
        public List<Order> Orders { get; set; } = new();
    }

    public class Order
    {
        public string Product { get; set; } = string.Empty;
        public int Quantity { get; set; }
        public decimal Price { get; set; }
    }

    class Program
    {
        // Async entry point.
        static async Task Main(string[] args)
        {
            const string jsonEndpoint = "https://example.com/api/customers"; // Replace with the real endpoint.
            const string templatePath = "TemplateWithSmartMarkers.xlsx";    // Path to the Excel template.
            const string outputPath   = "MergedResult.xlsx";               // Path for the merged workbook.

            // 1. Download JSON.
            string jsonContent;
            try
            {
                using HttpClient httpClient = new HttpClient();
                HttpResponseMessage response = await httpClient.GetAsync(jsonEndpoint);
                response.EnsureSuccessStatusCode();
                jsonContent = await response.Content.ReadAsStringAsync();
                Console.WriteLine("JSON successfully retrieved from the web service.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error while fetching JSON: {ex.Message}");
                return;
            }

            // 2. Deserialize JSON.
            List<Customer> customers;
            try
            {
                var options = new JsonSerializerOptions { PropertyNameCaseInsensitive = true };
                customers = JsonSerializer.Deserialize<List<Customer>>(jsonContent, options);
                if (customers == null)
                {
                    Console.Error.WriteLine("Deserialization returned null. Verify the JSON structure.");
                    return;
                }
                Console.WriteLine($"Deserialized {customers.Count} customer records.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error during JSON deserialization: {ex.Message}");
                return;
            }

            // 3. Load the Excel template.
            Workbook workbook;
            try
            {
                if (!File.Exists(templatePath))
                {
                    Console.Error.WriteLine($"Template file not found: '{templatePath}'.");
                    return;
                }
                workbook = new Workbook(templatePath);
                Console.WriteLine($"Template workbook loaded from '{templatePath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to load template workbook: {ex.Message}");
                return;
            }

            // 4. Convert the list to a DataSet (required by WorkbookDesigner in this version).
            DataSet dataSet = new DataSet();
            try
            {
                DataTable dtCustomers = new DataTable("Customers");
                dtCustomers.Columns.Add("Name", typeof(string));
                dtCustomers.Columns.Add("Age", typeof(int));

                foreach (var cust in customers)
                {
                    dtCustomers.Rows.Add(cust.Name, cust.Age);
                }

                dataSet.Tables.Add(dtCustomers);
                Console.WriteLine("Customer data converted to DataSet.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error while creating DataSet: {ex.Message}");
                return;
            }

            // 5. Process smart markers using WorkbookDesigner.
            try
            {
                var designer = new WorkbookDesigner(workbook);
                designer.SetDataSource(dataSet);
                designer.Process();
                Console.WriteLine("Smart marker processing completed successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Smart marker processing failed: {ex.Message}");
                return;
            }

            // 6. Save the merged workbook.
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Merged workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to save the merged workbook: {ex.Message}");
            }
        }
    }
}
