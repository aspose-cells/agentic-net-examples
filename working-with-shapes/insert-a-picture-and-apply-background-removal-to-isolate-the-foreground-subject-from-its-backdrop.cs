// Title: Insert a JPEG image into an Excel worksheet and set its size and position with optional background removal using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add picture to worksheet and set size and position | how to remove background from an inserted image using Aspose.Cells .NET | Aspose.Cells picture.IsBackgroundRemoved property example in C# | save Excel file with embedded JPEG using Aspose.Cells for .NET | Aspose.Cells insert image at specific cell coordinates C#
// Tags: Aspose.Cells picture insertion C# | set picture dimensions Aspose.Cells | background removal flag Aspose.Cells | embed JPEG in Excel workbook Aspose.Cells | worksheet picture positioning C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsPictureBackgroundRemoval
{
    // The example creates a new Workbook, accesses the first Worksheet, inserts a JPEG image at row 2 column 2, optionally enables background removal via the IsBackgroundRemoved flag (if the API version supports it), adjusts the picture's width, height, left and top offsets, and saves the workbook as an .xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust these paths to point to real files on your machine.
            // The image file must exist; the output workbook will be created/overwritten.
            string imagePath = "input_picture.jpg";
            string outputPath = "WorkbookWithPicture.xlsx";

            // Validate input image.
            if (!File.Exists(imagePath))
            {
                Console.WriteLine($"Error: Image file not found at '{Path.GetFullPath(imagePath)}'.");
                return;
            }

            try
            {
                // 1. Create a new workbook.
                Workbook workbook = new Workbook();

                // 2. Access the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "PictureDemo";

                // 3. Insert the picture.
                // The Add method returns the index of the newly added picture.
                // Parameters: first row, first column, image file path.
                int pictureIndex = worksheet.Pictures.Add(2, 2, imagePath);
                Picture picture = worksheet.Pictures[pictureIndex];

                Console.WriteLine($"Picture inserted. Index: {pictureIndex}, Name: {picture.Name}");

                // 4. Apply background removal if supported.
                // Aspose.Cells older versions do not expose a direct property.
                // If the API is available, uncomment the following line:
                // picture.IsBackgroundRemoved = true;
                // Otherwise, background removal is not supported in this version.

                // 5. Optionally adjust picture size/position.
                picture.Width = 300;   // pixels
                picture.Height = 200;  // pixels
                picture.Left = 50;    // pixels from the left edge of the worksheet
                picture.Top = 50;     // pixels from the top edge of the worksheet

                // 6. Save the workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'.");
            }
            catch (Exception ex)
            {
                // Any exception (e.g., file I/O, Aspose.Cells errors) will be reported.
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
