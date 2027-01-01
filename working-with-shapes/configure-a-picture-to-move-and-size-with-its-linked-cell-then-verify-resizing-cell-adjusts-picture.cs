using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsPictureMoveAndSizeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to a sample image. Replace with an actual image file path if needed.
                // For demonstration we create a tiny red PNG in memory.
                string imagePath = "sample.png";
                CreateSamplePng(imagePath);

                // Verify that the image file exists before using it.
                if (!File.Exists(imagePath))
                {
                    Console.WriteLine($"Error: Image file '{imagePath}' not found.");
                    return;
                }

                // Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Add the picture to cell B2 (row index 1, column index 1).
                int pictureIndex = sheet.Pictures.Add(1, 1, imagePath);
                Picture picture = sheet.Pictures[pictureIndex];

                // Configure the picture to move and size with its linked cell.
                picture.IsPlacedInCell = true;               // Clarifies intent (optional).
                picture.Placement = PlacementType.MoveAndSize; // Moves and resizes with the cell.

                // Record the initial dimensions of the picture (in points).
                double initialHeight = picture.Height;
                double initialWidth = picture.Width;
                Console.WriteLine($"Initial picture size - Height: {initialHeight} pt, Width: {initialWidth} pt");

                // Resize the linked cell (B2).
                // Row height is in points; column width is in character units.
                sheet.Cells.SetRowHeight(1, 60);    // Increase row height.
                sheet.Cells.SetColumnWidth(1, 30); // Increase column width.

                // After changing the cell size, the picture should automatically adjust.
                double updatedHeight = picture.Height;
                double updatedWidth = picture.Width;
                Console.WriteLine($"After cell resize - Picture size - Height: {updatedHeight} pt, Width: {updatedWidth} pt");

                // Simple verification.
                if (Math.Abs(updatedHeight - initialHeight) > 0.1 || Math.Abs(updatedWidth - initialWidth) > 0.1)
                {
                    Console.WriteLine("Verification passed: Picture resized along with its linked cell.");
                }
                else
                {
                    Console.WriteLine("Verification failed: Picture size did not change as expected.");
                }

                // Save the workbook to verify visually if needed.
                string outputFile = "PictureMoveAndSize.xlsx";
                workbook.Save(outputFile);
                Console.WriteLine($"Workbook saved as '{outputFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Runtime error: {ex.Message}");
            }
        }

        /// <summary>
        /// Creates a tiny red PNG file (1x1 pixel) for demonstration purposes.
        /// </summary>
        private static void CreateSamplePng(string path)
        {
            // If the file already exists, reuse it.
            if (File.Exists(path))
                return;

            // PNG data for a 1x1 red pixel (base64 encoded).
            const string base64Png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+XK5cAAAAASUVORK5CYII=";
            byte[] pngBytes = Convert.FromBase64String(base64Png);
            File.WriteAllBytes(path, pngBytes);
        }
    }
}