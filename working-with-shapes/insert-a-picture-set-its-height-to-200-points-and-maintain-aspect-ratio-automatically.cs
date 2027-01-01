// Title: Insert a picture into an Excel worksheet, set its height to 200 points, and preserve aspect ratio with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# insert image into worksheet and keep aspect ratio | set picture height in points using Aspose.Cells .NET | add picture from memory stream to Excel with locked aspect ratio Aspose.Cells | resize inserted picture to 200 points height while maintaining aspect ratio Aspose.Cells
// Tags: Aspose.Cells insert picture from stream | Aspose.Cells lock picture aspect ratio | Aspose.Cells set picture height points | Aspose.Cells resize picture maintain aspect ratio | Aspose.Cells picture dimensions Excel

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsPictureExample
{
    // Demonstrates how to add a picture to a worksheet from a memory stream, lock its aspect ratio, set the height to 200 points, and save the workbook using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Base64 encoded PNG (1x1 pixel, transparent). Replace with your own image if desired.
                const string base64Png = 
                    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/5+BAQAE/wJ" +
                    "X9ZcAAAAASUVORK5CYII=";

                // Convert the Base64 string to a byte array
                byte[] imageBytes = Convert.FromBase64String(base64Png);

                // Insert the picture into the worksheet at row 2, column 2 (zero‑based indexing)
                using (MemoryStream imageStream = new MemoryStream(imageBytes))
                {
                    int pictureIndex = worksheet.Pictures.Add(2, 2, imageStream);
                    Picture picture = worksheet.Pictures[pictureIndex];

                    // Lock the aspect ratio so that width adjusts automatically when height changes
                    picture.IsLockAspectRatio = true;

                    // Set the height to 200 points (Aspose.Cells uses points for picture dimensions)
                    picture.Height = 200;
                }

                // Save the workbook to a file
                string outputPath = "PictureWithAspectRatio.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
