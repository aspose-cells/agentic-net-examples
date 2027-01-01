// Title: Download an Excel workbook from a URL, apply Aspose.Cells smart markers, and upload the processed file to Azure Blob storage using a SAS URL (C#)
// Common Searches: C# download Excel workbook from HTTP URL and process smart markers with Aspose.Cells | How to use WorkbookDesigner to fill smart markers and save to Azure Blob in .NET | Upload a MemoryStream containing an XLSX file to Azure Blob storage using a SAS token in C# | Aspose.Cells example for loading a workbook from a remote URL and storing it in Azure Blob | Process smart markers from a DataTable and store the result in Azure Blob storage with C#
// Tags: Aspose.Cells WorkbookDesigner smart marker processing | HttpClient download Excel workbook C# | MemoryStream XLSX save Aspose.Cells | Azure Blob upload stream with SAS token C# | smart marker data binding DataTable Aspose.Cells

using System;
using System.Data;
using System.IO;
using System.Net.Http;
using System.Threading.Tasks;
using Aspose.Cells;

namespace SmartMarkerToAzureBlob
{
    // The program downloads an Excel workbook from a specified URL using HttpClient, fills smart markers with a DataTable via WorkbookDesigner, saves the updated workbook to a MemoryStream in XLSX format, and uploads the stream to Azure Blob storage through a SAS URL.
    class Program
    {
        // Entry point
        static async Task Main(string[] args)
        {
            // Expected arguments:
            // args[0] - URL of the source Excel workbook (must be accessible via HTTP/HTTPS)
            // args[1] - Azure Blob SAS URL (full URL including SAS token) for the resulting workbook
            // args[2] - (optional) not used, kept for compatibility
            // args[3] - (optional) not used, kept for compatibility

            if (args.Length < 2)
            {
                Console.WriteLine("Usage: SmartMarkerToAzureBlob <WorkbookUrl> <BlobSasUrl>");
                return;
            }

            string workbookUrl = args[0];
            string blobSasUrl = args[1];

            try
            {
                // 1. Download the workbook from the provided URL
                Workbook workbook = await LoadWorkbookFromUrlAsync(workbookUrl);

                // 2. Prepare sample data for smart markers
                DataTable data = CreateSampleData();

                // 3. Process smart markers using WorkbookDesigner
                ProcessSmartMarkers(workbook, data);

                // 4. Save the processed workbook to a memory stream
                using (MemoryStream outputStream = new MemoryStream())
                {
                    workbook.Save(outputStream, SaveFormat.Xlsx);
                    outputStream.Position = 0; // Reset stream position before upload

                    // 5. Upload the stream to Azure Blob Storage via REST API
                    await UploadToAzureBlobAsync(outputStream, blobSasUrl);
                }

                Console.WriteLine("Workbook processed and uploaded successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        // Downloads an Excel file from a URL and returns an Aspose.Cells Workbook instance
        private static async Task<Workbook> LoadWorkbookFromUrlAsync(string url)
        {
            using (HttpClient httpClient = new HttpClient())
            {
                // Ensure we get a successful response
                HttpResponseMessage response = await httpClient.GetAsync(url);
                response.EnsureSuccessStatusCode();

                // Read content as stream
                using (Stream stream = await response.Content.ReadAsStreamAsync())
                {
                    // Load workbook from stream
                    return new Workbook(stream);
                }
            }
        }

        // Creates a simple DataTable that matches the expected smart marker fields
        private static DataTable CreateSampleData()
        {
            DataTable table = new DataTable("Employees");
            table.Columns.Add("Name", typeof(string));
            table.Columns.Add("Age", typeof(int));
            table.Columns.Add("Department", typeof(string));

            table.Rows.Add("Alice Johnson", 30, "Finance");
            table.Rows.Add("Bob Smith", 45, "Engineering");
            table.Rows.Add("Carol White", 28, "Marketing");

            return table;
        }

        // Executes the smart marker processing on the workbook
        private static void ProcessSmartMarkers(Workbook workbook, DataTable dataSource)
        {
            // WorkbookDesigner works with the whole workbook
            WorkbookDesigner designer = new WorkbookDesigner(workbook);

            // Set the data source; the name "Employees" matches the DataTable.TableName
            designer.SetDataSource(dataSource);

            // Process all smart markers in the workbook
            designer.Process();
        }

        // Uploads a stream to Azure Blob Storage using a SAS URL
        private static async Task UploadToAzureBlobAsync(Stream contentStream, string blobSasUrl)
        {
            try
            {
                using (HttpClient httpClient = new HttpClient())
                {
                    // Azure Blob expects the content length header
                    HttpContent httpContent = new StreamContent(contentStream);
                    httpContent.Headers.Add("x-ms-blob-type", "BlockBlob");

                    HttpResponseMessage response = await httpClient.PutAsync(blobSasUrl, httpContent);
                    response.EnsureSuccessStatusCode();
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to upload to Azure Blob: {ex.Message}");
                throw;
            }
        }
    }
}
