using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AddPictureWithAltText
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the image file that will be inserted.
            // Ensure this file exists on the file system before running the program.
            const string imagePath = "sample.jpg";

            // Path where the resulting Excel file will be saved.
            const string outputPath = "PictureWithAltText.xlsx";

            // Verify that the image file exists.
            if (!File.Exists(imagePath))
            {
                Console.WriteLine($"Error: Image file not found at '{Path.GetFullPath(imagePath)}'.");
                return;
            }

            try
            {
                // Create a new workbook.
                Workbook workbook = new Workbook();

                // Get the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];

                // Get the shape collection of the worksheet.
                ShapeCollection shapes = worksheet.Shapes;

                // Define the position and size of the picture (in pixels).
                // Row and column indices are zero‑based.
                int topRow = 2;          // Row index where the picture's top‑left corner will be placed.
                int leftColumn = 2;      // Column index where the picture's top‑left corner will be placed.
                int widthScale = 100;    // Width as a percentage of the original image width.
                int heightScale = 100;   // Height as a percentage of the original image height.

                // Open the image file as a stream.
                using (FileStream imageStream = new FileStream(imagePath, FileMode.Open, FileAccess.Read))
                {
                    // Add the picture to the worksheet.
                    // This overload uses row/column indices and scaling percentages.
                    Picture picture = shapes.AddPicture(topRow, leftColumn, imageStream, widthScale, heightScale);

                    // Provide alternative (accessible) text for screen readers.
                    picture.AlternativeText = "A scenic view of mountains during sunrise.";

                    Console.WriteLine("Picture added successfully.");
                    Console.WriteLine($"Alternative text set to: \"{picture.AlternativeText}\"");
                }

                // Save the workbook to the specified output file.
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{Path.GetFullPath(outputPath)}'.");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors.
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}