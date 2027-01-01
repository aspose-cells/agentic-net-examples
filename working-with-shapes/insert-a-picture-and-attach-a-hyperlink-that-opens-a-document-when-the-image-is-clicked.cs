using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace InsertPictureWithHyperlink
{
    class Program
    {
        /// <summary>
        /// Inserts a picture into a worksheet and attaches a hyperlink that opens a document when the image is clicked.
        /// Usage:
        ///   InsertPictureWithHyperlink.exe <imagePath> <targetUrl> [outputPath]
        /// Example:
        ///   InsertPictureWithHyperlink.exe logo.png https://example.com/document.pdf result.xlsx
        /// </summary>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Error: Insufficient arguments.");
                Console.WriteLine("Usage: InsertPictureWithHyperlink.exe <imagePath> <targetUrl> [outputPath]");
                return;
            }

            string imagePath = args[0];
            string targetUrl = args[1];
            string outputPath = args.Length >= 3 ? args[2] : "OutputWithPicture.xlsx";

            // Verify that the image file exists
            if (!File.Exists(imagePath))
            {
                Console.WriteLine($"Error: Image file not found at '{imagePath}'.");
                return;
            }

            try
            {
                // Create a new workbook (empty)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Add the picture to the worksheet at row 2, column 2 (zero‑based indices)
                int pictureIndex;
                using (FileStream imageStream = new FileStream(imagePath, FileMode.Open, FileAccess.Read))
                {
                    pictureIndex = worksheet.Pictures.Add(1, 1, imageStream);
                }

                // Retrieve the picture object
                Picture picture = worksheet.Pictures[pictureIndex];

                // Set hyperlink properties directly on the picture's Hyperlink object
                picture.Hyperlink.Address = targetUrl;
                picture.Hyperlink.ScreenTip = "Click to open linked document";

                // Optional: adjust picture size (example: fit within 150x150 pixels)
                picture.Width = 150;
                picture.Height = 150;

                // Ensure output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook to the specified output file
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Success: Workbook saved to '{outputPath}'.");
                Console.WriteLine($"Picture inserted from '{imagePath}' with hyperlink to '{targetUrl}'.");
            }
            catch (Exception ex)
            {
                // Output full exception details for debugging
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}