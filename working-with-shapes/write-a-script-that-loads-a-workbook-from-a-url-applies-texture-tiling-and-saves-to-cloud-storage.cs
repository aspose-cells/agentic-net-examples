using System;
using System.IO;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static async Task Main()
    {
        try
        {
            // URL of the source workbook
            string sourceUrl = "https://example.com/source.xlsx";

            // Cloud storage upload URL (presigned URL or endpoint)
            string uploadUrl = "https://cloudstorage.example.com/upload/target.xlsx";

            // Authentication token for cloud storage (if required)
            string authToken = "YOUR_TOKEN";

            // Download the workbook into a byte array
            byte[] workbookData;
            using (HttpClient httpClient = new HttpClient())
            {
                workbookData = await httpClient.GetByteArrayAsync(sourceUrl);
            }

            // Load the workbook from the downloaded data
            Workbook workbook;
            using (MemoryStream ms = new MemoryStream(workbookData))
            {
                workbook = new Workbook(ms);
            }

            // Apply texture fill to a shape on the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Add a rectangle shape (type, upper left row, upper left column, top, left, height, width)
            Shape shape = sheet.Shapes.AddShape(
                MsoDrawingType.Rectangle, // shape type
                1,    // upper left row
                0,    // upper left column
                0,    // top (in points)
                0,    // left (in points)
                200,  // height (in points)
                100   // width (in points)
            );

            // Configure texture fill (using default texture)
            shape.Fill.FillType = FillType.Texture;
            // If a specific texture is required and supported, uncomment and use a valid enum value:
            // shape.Fill.Texture = TextureType.DiagonalCross;

            // Save the modified workbook to a memory stream
            byte[] modifiedData;
            using (MemoryStream outStream = new MemoryStream())
            {
                workbook.Save(outStream, SaveFormat.Xlsx);
                modifiedData = outStream.ToArray();
            }

            // Upload the modified workbook to cloud storage
            using (HttpClient httpClient = new HttpClient())
            {
                HttpRequestMessage request = new HttpRequestMessage(HttpMethod.Put, uploadUrl)
                {
                    Content = new ByteArrayContent(modifiedData)
                };
                request.Content.Headers.ContentType = new MediaTypeHeaderValue(
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
                request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", authToken);

                HttpResponseMessage response = await httpClient.SendAsync(request);
                response.EnsureSuccessStatusCode();
            }

            Console.WriteLine("Workbook loaded, texture applied, and uploaded successfully.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Error: {ex.Message}");
        }
    }
}