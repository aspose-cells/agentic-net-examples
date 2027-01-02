using System;
using System.IO;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsImageUpload
{
    class Program
    {
        // Entry point - async to allow awaiting HTTP calls
        static async Task Main(string[] args)
        {
            // Input Excel file (must exist in the working directory)
            const string inputExcelPath = "input.xlsx";

            // REST endpoint to receive the PNG image
            const string uploadUrl = "https://example.com/api/upload";

            // Validate input file
            if (!File.Exists(inputExcelPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputExcelPath}\" not found.");
                return;
            }

            // Prepare a memory stream that will hold the PNG image
            using var imageStream = new MemoryStream();

            try
            {
                // Load the workbook
                var workbook = new Workbook(inputExcelPath);

                // Get the first worksheet (you can change the index as needed)
                Worksheet worksheet = workbook.Worksheets[0];

                // Configure image rendering options
                var renderOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    OnePagePerSheet = true,          // Render the whole sheet as a single page
                    HorizontalResolution = 300,      // Optional: higher DPI for better quality
                    VerticalResolution = 300
                };

                // Create the SheetRender object
                var sheetRender = new SheetRender(worksheet, renderOptions);

                // Render the first (and only) page to the memory stream
                sheetRender.ToImage(0, imageStream);
                // Reset stream position for reading
                imageStream.Position = 0;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error during workbook rendering: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
                return;
            }

            // Prepare HTTP client and content
            using var httpClient = new HttpClient();

            // Build multipart/form-data content
            using var multipartContent = new MultipartFormDataContent();

            // Create the content for the image stream
            var imageContent = new StreamContent(imageStream);
            imageContent.Headers.ContentType = new MediaTypeHeaderValue("image/png");
            // The name "file" and filename "worksheet.png" can be adjusted to match the API contract
            multipartContent.Add(imageContent, "file", "worksheet.png");

            try
            {
                Console.WriteLine($"Uploading PNG image to {uploadUrl} ...");
                HttpResponseMessage response = await httpClient.PostAsync(uploadUrl, multipartContent);

                if (response.IsSuccessStatusCode)
                {
                    Console.WriteLine("Upload succeeded. Server response:");
                    string responseBody = await response.Content.ReadAsStringAsync();
                    Console.WriteLine(responseBody);
                }
                else
                {
                    Console.Error.WriteLine($"Upload failed. Status code: {(int)response.StatusCode} ({response.ReasonPhrase})");
                    string errorBody = await response.Content.ReadAsStringAsync();
                    Console.Error.WriteLine("Server response:");
                    Console.Error.WriteLine(errorBody);
                }
            }
            catch (HttpRequestException httpEx)
            {
                Console.Error.WriteLine($"HTTP request error: {httpEx.Message}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Unexpected error during upload: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}