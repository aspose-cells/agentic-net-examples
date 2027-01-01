// Title: Use Aspose.Cells WorkbookDesigner with a custom ICustomDataSource to fill smart markers from a REST JSON API in C#
// Common Searches: how to populate Aspose.Cells smart markers with data from a REST API in C# | binding a DataTable returned from a web service to smart markers using WorkbookDesigner | Aspose.Cells custom data source example for JSON API response | C# code to fetch JSON from jsonplaceholder and fill Excel smart markers | setting ICustomDataSource for smart markers in Aspose.Cells workbook | process smart markers after loading data from an HTTP endpoint in C#
// Tags: WorkbookDesigner bind DataTable to smart markers | custom ICustomDataSource implementation for JSON data | C# fetch JSON array and convert to DataTable | process smart markers and generate rows in Excel | save Aspose.Cells workbook as XLSX after smart marker processing

using System;
using System.Data;
using System.Net.Http;
using System.Text.Json;
using Aspose.Cells;

namespace SmartMarkerRestDemo
{
    // Helper class that fetches data from a REST API and converts it to a DataTable.
    // The example creates an Excel workbook with smart markers, retrieves post data from a public REST API, converts the JSON array into a DataTable, binds this table to the smart marker name "Posts" using WorkbookDesigner, processes the markers to repeat the template row for each record, and saves the populated workbook as an XLSX file.
    public class RestDataFetcher
    {
        private readonly HttpClient _httpClient = new HttpClient();

        // Retrieves the posts data as a DataTable.
        public DataTable GetPostsData()
        {
            const string apiUrl = "https://jsonplaceholder.typicode.com/posts";

            try
            {
                // Synchronous call – for demo purposes only.
                HttpResponseMessage response = _httpClient.GetAsync(apiUrl).Result;
                response.EnsureSuccessStatusCode();

                string json = response.Content.ReadAsStringAsync().Result;
                return JsonToDataTable(json);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error fetching data from REST API: {ex.Message}");
                return new DataTable(); // Return empty table to keep the engine stable.
            }
        }

        // Converts a JSON array into a DataTable (all columns are strings).
        private DataTable JsonToDataTable(string json)
        {
            DataTable table = new DataTable();

            using (JsonDocument doc = JsonDocument.Parse(json))
            {
                if (doc.RootElement.ValueKind != JsonValueKind.Array)
                    throw new InvalidOperationException("Expected a JSON array.");

                bool columnsCreated = false;

                foreach (JsonElement element in doc.RootElement.EnumerateArray())
                {
                    if (!columnsCreated)
                    {
                        foreach (JsonProperty prop in element.EnumerateObject())
                        {
                            table.Columns.Add(prop.Name, typeof(string));
                        }
                        columnsCreated = true;
                    }

                    DataRow row = table.NewRow();
                    foreach (JsonProperty prop in element.EnumerateObject())
                    {
                        row[prop.Name] = prop.Value.ToString();
                    }
                    table.Rows.Add(row);
                }
            }

            return table;
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Create a workbook that contains smart markers.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Header row
            cells["A1"].PutValue("Post ID");
            cells["B1"].PutValue("User ID");
            cells["C1"].PutValue("Title");
            cells["D1"].PutValue("Body");

            // Smart marker row – the engine will repeat this row for each record.
            // The name "Posts" matches the data source name we will provide.
            cells["A2"].PutValue("&=Posts.id&");
            cells["B2"].PutValue("&=Posts.userId&");
            cells["C2"].PutValue("&=Posts.title&");
            cells["D2"].PutValue("&=Posts.body&");

            // -----------------------------------------------------------------
            // 2. Retrieve data from the REST API.
            // -----------------------------------------------------------------
            RestDataFetcher fetcher = new RestDataFetcher();
            DataTable postsTable = fetcher.GetPostsData();

            // -----------------------------------------------------------------
            // 3. Set up the WorkbookDesigner and bind the data source.
            // -----------------------------------------------------------------
            WorkbookDesigner designer = new WorkbookDesigner(workbook);

            // Bind the DataTable to the smart marker name "Posts".
            try
            {
                designer.SetDataSource("Posts", postsTable);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error binding data source: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 4. Process the smart markers.
            // -----------------------------------------------------------------
            try
            {
                designer.Process();
                Console.WriteLine("Smart markers processed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during smart marker processing: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 5. Save the result.
            // -----------------------------------------------------------------
            const string outputPath = "SmartMarkerResult.xlsx";
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}
