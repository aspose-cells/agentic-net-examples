// Title: How to download an image from a URL and use it as a texture fill for a rectangle shape in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# download image from URL and apply as shape texture | set texture fill on rectangle shape using image bytes in Aspose.Cells | use HttpClient to fetch image and assign to shape fill in Excel with Aspose.Cells | tile downloaded web image as texture for a shape in Aspose.Cells workbook | apply web image as fill pattern to rectangle shape in .NET Excel library
// Tags: shape texture fill Aspose.Cells | download image bytes HttpClient C# | rectangle shape texture Aspose.Cells | texture fill tiling Aspose.Cells | apply web image as shape fill .NET | Aspose.Cells workbook shape fill from URL | image data texture fill Excel .NET

using System;
using System.IO;
using System.Net.Http;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example downloads an image from a public URL using HttpClient, creates a new workbook, adds a rectangle shape, sets its FillType to Texture, assigns the downloaded image bytes to the TextureFill (enabling tiling), and saves the workbook as an Excel file.
class Program
{
    static void Main()
    {
        // URL of the image to be used as texture.
        // This example uses a publicly accessible image.
        const string imageUrl = "https://www.aspose.com/images/aspose-logo.png";

        // Destination file for the generated workbook.
        const string outputFile = "TextureFromUrl.xlsx";

        try
        {
            // Download the image data.
            byte[] imageData = DownloadImage(imageUrl);
            Console.WriteLine($"Image downloaded successfully ({imageData.Length} bytes).");

            // Create a new workbook and get the first worksheet.
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Add a rectangle shape that will receive the texture.
            // Parameters: upperLeftRow, top, upperLeftColumn, left, height, width
            Shape rectangle = worksheet.Shapes.AddRectangle(2, 0, 2, 0, 200, 300);
            Console.WriteLine("Rectangle shape added to the worksheet.");

            // Configure the shape to use a texture fill.
            rectangle.Fill.FillType = FillType.Texture;
            TextureFill textureFill = rectangle.Fill.TextureFill;

            // Assign the downloaded image as the texture.
            textureFill.ImageData = imageData;
            textureFill.IsTiling = true; // Tile the picture across the shape.
            textureFill.Scale = 1.0;     // No scaling; use original size.

            Console.WriteLine("Texture fill applied to the shape.");

            // Save the workbook.
            workbook.Save(outputFile);
            Console.WriteLine($"Workbook saved as '{outputFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }

    /// <param name="url">The URL of the image.</param>
    /// <returns>Byte array containing the image data.</returns>
    private static byte[] DownloadImage(string url)
    {
        using (HttpClient client = new HttpClient())
        {
            // Set a reasonable timeout.
            client.Timeout = TimeSpan.FromSeconds(30);

            // Synchronously get the image bytes.
            HttpResponseMessage response = client.GetAsync(url).GetAwaiter().GetResult();
            response.EnsureSuccessStatusCode();

            return response.Content.ReadAsByteArrayAsync().GetAwaiter().GetResult();
        }
    }
}
