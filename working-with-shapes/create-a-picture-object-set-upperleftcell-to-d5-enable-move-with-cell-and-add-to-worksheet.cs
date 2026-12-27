using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsPictureDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to an image file that will be inserted.
            // Replace this with a valid image path on your machine.
            string imagePath = "sample_image.png";

            // If the image does not exist, create a minimal placeholder PNG.
            if (!File.Exists(imagePath))
            {
                Console.WriteLine($"Image file \"{imagePath}\" not found. Creating a placeholder image.");

                // A 1x1 pixel transparent PNG (base64 encoded).
                const string pngBase64 =
                    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+XK2cAAAAASUVORK5CYII=";
                byte[] pngBytes = Convert.FromBase64String(pngBase64);
                File.WriteAllBytes(imagePath, pngBytes);
            }

            try
            {
                // Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Add the picture to the worksheet.
                // The Add method returns the index of the picture in the worksheet's Pictures collection.
                int pictureIndex = worksheet.Pictures.Add(0, 0, imagePath);
                Picture picture = worksheet.Pictures[pictureIndex];

                // Set the upper‑left cell of the picture to D5.
                // Aspose.Cells uses zero‑based indices: column D = 3, row 5 = 4.
                picture.UpperLeftColumn = 3; // Column D
                picture.UpperLeftRow = 4;    // Row 5

                // Enable "move with cells" behavior.
                picture.Placement = PlacementType.Move;

                // Place the picture inside the cell so it resizes with the cell.
                picture.IsPlacedInCell = true;

                // Save the workbook.
                string outputPath = "PictureWithPlacement.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{Path.GetFullPath(outputPath)}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}