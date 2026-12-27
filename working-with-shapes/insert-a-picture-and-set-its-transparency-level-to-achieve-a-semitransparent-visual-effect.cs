using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsPictureTransparencyDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source picture file (replace with an actual image file path)
            string picturePath = "sample_picture.png";

            // Verify that the picture file exists
            if (!File.Exists(picturePath))
            {
                Console.WriteLine($"Error: Picture file not found at '{Path.GetFullPath(picturePath)}'.");
                Console.WriteLine("Please place a valid image file at the specified location and rerun the program.");
                return;
            }

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Insert the picture at cell B2 (row index 1, column index 1)
            // The Add method returns the index of the picture in the worksheet's Pictures collection
            int pictureIndex = worksheet.Pictures.Add(1, 1, picturePath);
            Picture picture = worksheet.Pictures[pictureIndex];

            // Set the picture's size (optional, adjust as needed)
            picture.Width = 200;   // pixels
            picture.Height = 150;  // pixels

            // Apply semi‑transparent effect
            // The Fill.Transparency property accepts a value between 0 (opaque) and 1 (fully transparent)
            // 0.5f results in 50 % transparency
            picture.Fill.Transparency = 0.5f;

            // Optional: give the picture a border to better visualize the transparency effect
            picture.BorderLineColor = System.Drawing.Color.DarkGray;
            picture.BorderWeight = 2; // points

            // Save the workbook to a file
            string outputPath = "Workbook_With_Transparent_Picture.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'.");
            Console.WriteLine("The inserted picture has 50% transparency applied.");
        }
    }
}