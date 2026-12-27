using System;
using System.IO;
using System.Net.Http;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace LinkedPictureDemo
{
    class Program
    {
        static async Task Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Insert a linked picture with an initial source URL
                // -----------------------------------------------------------------
                string initialImageUrl = "https://example.com/initial_image.jpg";

                // Position and size of the picture (row, column, height, width in pixels)
                int topRow = 2;          // zero‑based row index
                int leftColumn = 2;      // zero‑based column index
                int pictureHeight = 150; // pixels
                int pictureWidth = 200;  // pixels

                // Add the linked picture
                Picture linkedPic = sheet.Shapes.AddLinkedPicture(
                    topRow, leftColumn, pictureHeight, pictureWidth, initialImageUrl);

                Console.WriteLine($"Linked picture added with source: {initialImageUrl}");

                // -----------------------------------------------------------------
                // 3. Change the source URL of the linked picture to a new image
                // -----------------------------------------------------------------
                // Store layout information from the existing picture (properties are inherited from Shape)
                int currentTopRow = linkedPic.UpperLeftRow;
                int currentLeftColumn = linkedPic.UpperLeftColumn;
                int currentHeight = linkedPic.Height;
                int currentWidth = linkedPic.Width;

                // Remove the old picture from the worksheet's picture collection
                int oldPicIndex = sheet.Pictures.Count - 1; // the picture we just added is the last one
                if (oldPicIndex >= 0)
                {
                    sheet.Pictures.RemoveAt(oldPicIndex);
                    Console.WriteLine("Old linked picture removed.");
                }

                // Define the new image URL
                string newImageUrl = "https://example.com/updated_image.jpg";

                // Add a new linked picture using the saved layout
                Picture updatedPic = sheet.Shapes.AddLinkedPicture(
                    currentTopRow, currentLeftColumn, currentHeight, currentWidth, newImageUrl);

                Console.WriteLine($"Linked picture source updated to: {newImageUrl}");

                // -----------------------------------------------------------------
                // 4. Refresh the picture (embed the latest image data)
                // -----------------------------------------------------------------
                try
                {
                    using (HttpClient client = new HttpClient())
                    {
                        byte[] imageBytes = await client.GetByteArrayAsync(newImageUrl);
                        // Embed the image data into the picture, converting it from linked to embedded
                        updatedPic.Data = imageBytes;
                        Console.WriteLine("Picture refreshed and embedded with the latest image data.");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to download or embed the new image: {ex.Message}");
                    Console.WriteLine("The workbook will still contain the linked picture reference.");
                }

                // -----------------------------------------------------------------
                // 5. Save the workbook
                // -----------------------------------------------------------------
                string outputPath = "LinkedPictureDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}