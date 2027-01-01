using System;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace LinkedPictureDemo
{
    class Program
    {
        // Entry point – C# 7.1+ supports async Main
        static async Task Main(string[] args)
        {
            // URL of the picture on the secure intranet
            const string imageUrl = "https://intranet.example.com/images/sample.png";

            // Example of an authentication token; replace with real credentials as needed
            const string authScheme = "Bearer";
            const string authToken = "YOUR_ACCESS_TOKEN";

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Try to insert a linked picture directly.
            // This will succeed only if the server does not require authentication
            // or if the current process already has the necessary network credentials.
            bool linkedPictureAdded = false;
            try
            {
                // AddLinkedPicture expects the URL of the external image.
                // The picture will remain linked – it is not embedded in the file.
                sheet.Shapes.AddLinkedPicture(
                    topRow: 2,          // Row index (0‑based) where the picture's top‑left corner will be placed
                    leftColumn: 2,      // Column index (0‑based) where the picture's top‑left corner will be placed
                    height: 200,        // Height in pixels
                    width: 200,         // Width in pixels
                    sourceFullName: imageUrl);

                linkedPictureAdded = true;
                Console.WriteLine("Linked picture added successfully.");
            }
            catch (Exception ex)
            {
                // If the server requires authentication, Aspose.Cells will throw an exception.
                // We treat any exception here as a signal to try authenticated download.
                Console.WriteLine($"AddLinkedPicture failed: {ex.Message}");
                if (ex is WebException webEx &&
                    (webEx.Status == WebExceptionStatus.ProtocolError ||
                     webEx.Status == WebExceptionStatus.TrustFailure))
                {
                    // Specific handling for HTTP errors (e.g., 401/403)
                    if (webEx.Response is HttpWebResponse response &&
                        (response.StatusCode == HttpStatusCode.Unauthorized ||
                         response.StatusCode == HttpStatusCode.Forbidden))
                    {
                        Console.WriteLine("Access denied while trying to link the picture.");
                    }
                }
            }

            // If linked picture could not be added, download the image with authentication
            // and embed it as a regular picture.
            if (!linkedPictureAdded)
            {
                try
                {
                    using (HttpClient client = new HttpClient())
                    {
                        // Configure authentication header
                        client.DefaultRequestHeaders.Authorization =
                            new AuthenticationHeaderValue(authScheme, authToken);

                        // Optional: add any additional headers required by the intranet service
                        // client.DefaultRequestHeaders.Add("Custom-Header", "value");

                        HttpResponseMessage response = await client.GetAsync(imageUrl);
                        if (response.IsSuccessStatusCode)
                        {
                            using (Stream imageStream = await response.Content.ReadAsStreamAsync())
                            {
                                // AddPicture embeds the image into the workbook.
                                // Parameters: topRow, leftColumn, bottomRow, rightColumn, stream
                                // We'll place it at the same location as the attempted linked picture.
                                sheet.Shapes.AddPicture(
                                    topRow: 2,
                                    leftColumn: 2,
                                    bottomRow: 2,
                                    rightColumn: 2,
                                    stream: imageStream);

                                Console.WriteLine("Picture downloaded with authentication and embedded successfully.");
                            }
                        }
                        else if (response.StatusCode == HttpStatusCode.Unauthorized ||
                                 response.StatusCode == HttpStatusCode.Forbidden)
                        {
                            Console.WriteLine($"Authentication failed: {response.StatusCode} - Access denied.");
                        }
                        else
                        {
                            Console.WriteLine($"Failed to download image. HTTP status: {response.StatusCode}");
                        }
                    }
                }
                catch (Exception downloadEx)
                {
                    Console.WriteLine($"Error during authenticated download: {downloadEx.Message}");
                }
            }

            // Save the workbook
            const string outputPath = "LinkedPictureDemo.xlsx";
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception saveEx)
            {
                Console.WriteLine($"Failed to save workbook: {saveEx.Message}");
            }
        }
    }
}