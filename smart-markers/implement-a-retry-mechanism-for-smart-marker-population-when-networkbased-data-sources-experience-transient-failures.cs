// Title: Implement exponential back‑off retry for Aspose.Cells smart marker population from a web API in C#
// Common Searches: C# Aspose.Cells WorkbookDesigner retry on transient HTTP errors when populating smart markers | How to add exponential backoff to smart marker data source retrieval in Aspose.Cells | Using HttpClient retry logic to fetch data for Aspose.Cells smart markers | Fallback to in‑memory DataTable for Aspose.Cells smart marker processing on network failure | Sample code for retrying smart marker population in Aspose.Cells with exponential backoff
// Tags: exponential backoff retry Aspose.Cells WorkbookDesigner | smart marker population retry C# | transient HTTP error handling Aspose.Cells | fallback DataTable for smart markers | web API data source retry Aspose.Cells

using System;
using System.Data;
using System.IO;
using System.Net.Http;
using System.Text.Json;
using System.Threading.Tasks;
using Aspose.Cells;

namespace SmartMarkerRetryDemo
{
    // Demonstrates creating a template workbook with smart markers, retrieving product data from a web API using an exponential‑backoff retry loop (with fallback in‑memory DataTable), and processing the smart markers via WorkbookDesigner inside a retry loop before saving the result workbook.
    class Program
    {
        // Configuration for retry logic
        private const int MaxRetryAttempts = 5;
        private const int BaseDelayMilliseconds = 500; // initial delay for exponential back‑off

        static async Task<int> Main(string[] args)
        {
            const string templatePath = "SmartMarkerTemplate.xlsx";
            const string outputPath = "SmartMarkerResult.xlsx";

            // Ensure Aspose.Cells license is set if you have one.
            // License license = new License();
            // license.SetLicense("Aspose.Cells.lic");

            try
            {
                // Step 1: Create a simple template workbook with smart markers (for demo purposes)
                CreateTemplateWorkbook(templatePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create template workbook: {ex.Message}");
                return 1;
            }

            // Step 2: Fetch data from a network source with retry logic
            DataTable dataTable;
            try
            {
                dataTable = await FetchDataWithRetryAsync("https://example.com/api/products");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to retrieve data after retries: {ex.Message}");
                Console.WriteLine("Using fallback sample data.");
                dataTable = GetFallbackData();
            }

            // Step 3: Populate smart markers using WorkbookDesigner with retry
            try
            {
                PopulateSmartMarkersWithRetry(templatePath, outputPath, dataTable);
                Console.WriteLine($"Smart marker population succeeded. Output saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during smart marker processing: {ex.Message}");
                return 1;
            }

            return 0;
        }

        private static void CreateTemplateWorkbook(string filePath)
        {
            // Ensure the directory exists
            string directory = Path.GetDirectoryName(filePath);
            if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                Directory.CreateDirectory(directory);

            var wb = new Workbook();
            var ws = wb.Worksheets[0];
            ws.Name = "Template";

            // Header row
            ws.Cells["A1"].PutValue("Product ID");
            ws.Cells["B1"].PutValue("Product Name");
            ws.Cells["C1"].PutValue("Price");

            // Smart marker row – the marker tells Aspose.Cells to repeat this row for each record in "Products"
            ws.Cells["A2"].PutValue("&=Products.ProductID");
            ws.Cells["B2"].PutValue("&=Products.ProductName");
            ws.Cells["C2"].PutValue("&=Products.Price");

            // Save the template
            wb.Save(filePath);
        }

        private static async Task<DataTable> FetchDataWithRetryAsync(string requestUri)
        {
            using var httpClient = new HttpClient();

            for (int attempt = 1; attempt <= MaxRetryAttempts; attempt++)
            {
                try
                {
                    Console.WriteLine($"Attempt {attempt} to fetch data from '{requestUri}'...");
                    using var response = await httpClient.GetAsync(requestUri);
                    response.EnsureSuccessStatusCode();

                    string json = await response.Content.ReadAsStringAsync();

                    var options = new JsonSerializerOptions { PropertyNameCaseInsensitive = true };
                    var records = JsonSerializer.Deserialize<JsonElement[]>(json, options);

                    var table = new DataTable("Products");
                    table.Columns.Add("ProductID", typeof(int));
                    table.Columns.Add("ProductName", typeof(string));
                    table.Columns.Add("Price", typeof(double));

                    foreach (var record in records)
                    {
                        var row = table.NewRow();
                        row["ProductID"] = record.GetProperty("ProductID").GetInt32();
                        row["ProductName"] = record.GetProperty("ProductName").GetString();
                        row["Price"] = record.GetProperty("Price").GetDouble();
                        table.Rows.Add(row);
                    }

                    Console.WriteLine("Data retrieval succeeded.");
                    return table;
                }
                catch (HttpRequestException ex) when (IsTransient(ex))
                {
                    Console.WriteLine($"Transient error encountered: {ex.Message}");
                    if (attempt == MaxRetryAttempts) throw;
                    int delay = ComputeDelay(attempt);
                    Console.WriteLine($"Waiting {delay} ms before next retry...");
                    await Task.Delay(delay);
                }
                catch (Exception ex) when (attempt < MaxRetryAttempts)
                {
                    Console.WriteLine($"Error: {ex.Message}");
                    int delay = ComputeDelay(attempt);
                    Console.WriteLine($"Waiting {delay} ms before next retry...");
                    await Task.Delay(delay);
                }
            }

            throw new InvalidOperationException("Unexpected exit from retry loop.");
        }

        // Simple transient detection – treat 5xx and network errors as transient
        private static bool IsTransient(HttpRequestException ex)
        {
            if (ex.StatusCode.HasValue)
            {
                int code = (int)ex.StatusCode.Value;
                return code >= 500 && code < 600;
            }
            return true; // assume other HttpRequestExceptions are transient
        }

        private static int ComputeDelay(int attempt)
        {
            var random = new Random();
            int jitter = random.Next(0, 100);
            return (int)(BaseDelayMilliseconds * Math.Pow(2, attempt - 1)) + jitter;
        }

        // Generates a small in‑memory DataTable used when network retrieval fails
        private static DataTable GetFallbackData()
        {
            var table = new DataTable("Products");
            table.Columns.Add("ProductID", typeof(int));
            table.Columns.Add("ProductName", typeof(string));
            table.Columns.Add("Price", typeof(double));

            table.Rows.Add(1, "Sample Product A", 9.99);
            table.Rows.Add(2, "Sample Product B", 19.49);
            table.Rows.Add(3, "Sample Product C", 5.75);

            return table;
        }

        private static void PopulateSmartMarkersWithRetry(string templatePath, string outputPath, DataTable data)
        {
            for (int attempt = 1; attempt <= MaxRetryAttempts; attempt++)
            {
                try
                {
                    // Verify template file exists before loading
                    if (!File.Exists(templatePath))
                        throw new FileNotFoundException($"Template file not found: {templatePath}");

                    var workbook = new Workbook(templatePath);
                    var designer = new WorkbookDesigner(workbook);
                    designer.SetDataSource(data);
                    designer.Process();

                    // Ensure the output directory exists
                    string outDir = Path.GetDirectoryName(outputPath);
                    if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
                        Directory.CreateDirectory(outDir);

                    workbook.Save(outputPath);
                    return; // success
                }
                catch (Exception ex) when (attempt < MaxRetryAttempts)
                {
                    Console.WriteLine($"Smart marker processing error (attempt {attempt}): {ex.Message}");
                    int delay = ComputeDelay(attempt);
                    Console.WriteLine($"Waiting {delay} ms before retrying smart marker processing...");
                    Task.Delay(delay).Wait();
                }
            }

            throw new InvalidOperationException("Failed to process smart markers after multiple attempts.");
        }
    }
}
