using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        // Path to the source image file. Adjust as needed.
        string imagePath = "sample.jpg";

        if (!File.Exists(imagePath))
        {
            Console.WriteLine($"Error: Image file '{imagePath}' not found.");
            return;
        }

        try
        {
            // Create a new workbook and get the first worksheet.
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Add the picture to the worksheet at cell B2 (row index 1, column index 1).
            int pictureIndex = sheet.Pictures.Add(1, 1, imagePath);
            Picture picture = sheet.Pictures[pictureIndex];

            // Retrieve the original dimensions of the picture.
            int originalWidth = picture.OriginalWidth;   // in pixels
            int originalHeight = picture.OriginalHeight; // in pixels

            Console.WriteLine($"Original picture size: {originalWidth}x{originalHeight} pixels.");

            // Determine cropping offsets to keep only the central 50% of the image.
            // Crop 25% from each side (left, right, top, bottom).
            int cropX = originalWidth / 4;
            int cropY = originalHeight / 4;

            // Apply cropping using UpperDeltaX/Y and LowerDeltaX/Y.
            // UpperDelta* trims from the top/left, LowerDelta* trims from the bottom/right.
            picture.UpperDeltaX = cropX;
            picture.UpperDeltaY = cropY;
            picture.LowerDeltaX = cropX;
            picture.LowerDeltaY = cropY;

            Console.WriteLine($"Applied cropping: {cropX}px left/right, {cropY}px top/bottom.");

            // Optionally, adjust picture size to fit the cell area after cropping.
            // Here we keep the original display size.
            picture.Width = originalWidth - (cropX * 2);
            picture.Height = originalHeight - (cropY * 2);

            // Save the workbook.
            string outputPath = "CroppedImage.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}