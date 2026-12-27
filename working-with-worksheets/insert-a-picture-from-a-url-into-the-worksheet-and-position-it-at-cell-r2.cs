using System;
using System.IO;
using System.Net.Http;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        // URL of the picture to insert
        const string imageUrl = "https://example.com/sample-image.jpg";

        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];

        // Download the image data into a memory stream
        byte[] imageBytes;
        try
        {
            using (HttpClient client = new HttpClient())
            {
                HttpResponseMessage response = client.GetAsync(imageUrl).Result;
                response.EnsureSuccessStatusCode();
                imageBytes = response.Content.ReadAsByteArrayAsync().Result;
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to download image from '{imageUrl}'. Error: {ex.Message}");
            return;
        }

        // Add the picture to the worksheet positioned at cell R2
        // Column R = index 17 (0‑based), Row 2 = index 1 (0‑based)
        using (MemoryStream ms = new MemoryStream(imageBytes))
        {
            // WidthScale and HeightScale are percentages; 100 means original size
            Picture picture = worksheet.Shapes.AddPicture(1, 17, ms, 100, 100);
            if (picture == null)
            {
                Console.WriteLine("Failed to add picture to the worksheet.");
                return;
            }
        }

        // Save the workbook
        const string outputPath = "PictureInserted.xlsx";
        try
        {
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook. Error: {ex.Message}");
        }
    }
}