using System;
using System.IO;
using System.Net.Http;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        // URL of the image to embed
        const string imageUrl = "https://example.com/sample.jpg";

        // Path where the resulting workbook will be saved
        const string outputFile = "EmbeddedPicture.xlsx";

        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];

        // Download the image and embed it into the worksheet
        try
        {
            using (HttpClient httpClient = new HttpClient())
            using (Stream imageStream = httpClient.GetStreamAsync(imageUrl).Result)
            {
                // Define the cell range that will contain the picture (B2:D6 in this example)
                int topRow = 1;      // Row index for B2 (zero‑based)
                int leftColumn = 1;  // Column index for B2
                int bottomRow = 5;   // Row index for D6
                int rightColumn = 3; // Column index for D6

                // Add the picture to the worksheet using the stream (embedded, not linked)
                Picture picture = worksheet.Shapes.AddPicture(topRow, leftColumn, bottomRow, rightColumn, imageStream);

                Console.WriteLine($"Picture added successfully. Original size: {picture.OriginalWidth}x{picture.OriginalHeight} pixels.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to add picture from URL '{imageUrl}'. Error: {ex.Message}");
            return;
        }

        // Save the workbook
        try
        {
            workbook.Save(outputFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook. Error: {ex.Message}");
        }
    }
}