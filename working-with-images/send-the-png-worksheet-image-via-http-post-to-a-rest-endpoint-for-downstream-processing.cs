using System;
using System.IO;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsImagePost
{
    class Program
    {
        // Replace with the actual endpoint you want to POST the image to.
        private const string RestEndpoint = "https://example.com/api/upload";

        static async Task Main(string[] args)
        {
            try
            {
                // 1. Create a workbook and populate it with sample data.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Sample data
                sheet.Cells["A1"].PutValue("Name");
                sheet.Cells["B1"].PutValue("Score");
                sheet.Cells["A2"].PutValue("Alice");
                sheet.Cells["B2"].PutValue(85);
                sheet.Cells["A3"].PutValue("Bob");
                sheet.Cells["B3"].PutValue(92);
                sheet.Cells["A4"].PutValue("Charlie");
                sheet.Cells["B4"].PutValue(78);

                // 2. Configure rendering options for PNG output.
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    OnePagePerSheet = true,
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                // 3. Render the first (and only) page of the worksheet to a memory stream.
                using (MemoryStream imageStream = new MemoryStream())
                {
                    SheetRender renderer = new SheetRender(sheet, renderOptions);
                    if (renderer.PageCount == 0)
                    {
                        Console.WriteLine("No pages were generated for the worksheet.");
                        return;
                    }

                    // Render page 0 (first page) to the stream.
                    renderer.ToImage(0, imageStream);
                    imageStream.Position = 0; // Reset stream position for reading.

                    // 4. Prepare HTTP client and content.
                    using (HttpClient httpClient = new HttpClient())
                    {
                        using (var content = new MultipartFormDataContent())
                        {
                            var imageContent = new StreamContent(imageStream);
                            imageContent.Headers.ContentType = new MediaTypeHeaderValue("image/png");
                            // The name "file" and filename "worksheet.png" can be adjusted as needed by the API.
                            content.Add(imageContent, "file", "worksheet.png");

                            Console.WriteLine($"Posting PNG image to {RestEndpoint} ...");
                            HttpResponseMessage response = await httpClient.PostAsync(RestEndpoint, content);

                            if (response.IsSuccessStatusCode)
                            {
                                Console.WriteLine($"Success! Server responded with status code {(int)response.StatusCode}.");
                                string responseBody = await response.Content.ReadAsStringAsync();
                                Console.WriteLine("Response body:");
                                Console.WriteLine(responseBody);
                            }
                            else
                            {
                                Console.WriteLine($"Failed to post image. Status code: {(int)response.StatusCode} ({response.ReasonPhrase})");
                                string errorBody = await response.Content.ReadAsStringAsync();
                                Console.WriteLine("Error details:");
                                Console.WriteLine(errorBody);
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}