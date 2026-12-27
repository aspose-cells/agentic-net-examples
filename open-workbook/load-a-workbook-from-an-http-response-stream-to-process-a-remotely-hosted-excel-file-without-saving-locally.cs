using System;
using System.IO;
using System.Net.Http;
using System.Threading.Tasks;
using Aspose.Cells;

namespace AsposeCellsHttpExample
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Demonstrates loading an Excel workbook directly from an HTTP response stream,
        /// reading some data, and optionally saving the workbook to a memory stream without touching the file system.
        /// </summary>
        static async Task Main(string[] args)
        {
            // URL of the remote Excel file (XLSX). Replace with a valid publicly accessible URL.
            const string excelUrl = "https://example.com/sample.xlsx";

            // Create a single HttpClient instance for the whole application.
            using HttpClient httpClient = new HttpClient();

            try
            {
                Console.WriteLine($"Downloading Excel file from: {excelUrl}");

                // Send GET request and ensure success status code.
                using HttpResponseMessage response = await httpClient.GetAsync(excelUrl, HttpCompletionOption.ResponseHeadersRead);
                response.EnsureSuccessStatusCode();

                // Obtain the response content stream.
                await using Stream httpStream = await response.Content.ReadAsStreamAsync();

                // Load the workbook directly from the HTTP stream.
                // The Workbook(Stream) constructor reads the entire stream internally.
                Workbook workbook = new Workbook(httpStream);

                // Example processing: read the first worksheet and output the first few cell values.
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                Console.WriteLine($"Worksheet name: {sheet.Name}");
                Console.WriteLine("First 5 rows (A and B columns):");

                for (int row = 0; row < 5; row++)
                {
                    string aValue = cells[row, 0].StringValue; // Column A
                    string bValue = cells[row, 1].StringValue; // Column B
                    Console.WriteLine($"Row {row + 1}: A = {aValue}, B = {bValue}");
                }

                // Optional: Save the workbook to a memory stream in XLSX format.
                using MemoryStream memoryStream = new MemoryStream();
                workbook.Save(memoryStream, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to memory stream. Size = {memoryStream.Length} bytes.");

                // If you need the byte array for further processing (e.g., sending to another service):
                byte[] workbookBytes = memoryStream.ToArray();
                Console.WriteLine($"Byte array length: {workbookBytes.Length}");

                // Clean up
                workbook.Dispose();
                Console.WriteLine("Processing completed successfully.");
            }
            catch (HttpRequestException httpEx)
            {
                Console.Error.WriteLine($"HTTP request failed: {httpEx.Message}");
            }
            catch (CellsException cellsEx)
            {
                Console.Error.WriteLine($"Aspose.Cells error (Code: {cellsEx.Code}): {cellsEx.Message}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}