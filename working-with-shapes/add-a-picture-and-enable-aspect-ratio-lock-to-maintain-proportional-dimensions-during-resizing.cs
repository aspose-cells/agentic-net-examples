using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main(string[] args)
    {
        // Path to the image that will be inserted.
        string imagePath = "sample.jpg";

        // Verify that the image file exists before proceeding.
        if (!File.Exists(imagePath))
        {
            Console.WriteLine($"Error: Image file \"{imagePath}\" not found.");
            return;
        }

        try
        {
            // 1. Create a new workbook and obtain the first worksheet.
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // 2. Add the picture to the worksheet at row 2, column 2 (zero‑based indices).
            int pictureIndex = worksheet.Pictures.Add(2, 2, imagePath);
            Picture picture = worksheet.Pictures[pictureIndex];

            // 3. Lock the aspect ratio so that resizing preserves proportions.
            // The property is defined in the base Shape class.
            picture.IsAspectRatioLocked = true;

            // Demonstrate that the lock works by changing the width.
            Console.WriteLine($"Original size: Width={picture.Width} px, Height={picture.Height} px");
            picture.Width = picture.Width * 2; // double the width; height adjusts automatically.
            Console.WriteLine($"After resizing (aspect ratio locked): Width={picture.Width} px, Height={picture.Height} px");

            // 4. Save the workbook.
            string outputPath = "PictureWithAspectRatioLock.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An exception occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}