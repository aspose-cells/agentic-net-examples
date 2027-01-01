// Title: Move a picture shape to the back of an Excel worksheet using Aspose.Cells ToFrontOrBack(-1) in C#
// Common Searches: how to change Z-order of a picture in Aspose.Cells C# | Aspose.Cells C# send picture shape behind other shapes | using ToFrontOrBack method with a negative value in Aspose.Cells | programmatically move Excel picture to back layer with Aspose.Cells | C# example for adjusting picture layering in an Aspose.Cells workbook
// Tags: Aspose.Cells picture ToFrontOrBack | C# Aspose.Cells shape Z-order manipulation | Excel worksheet picture layering Aspose.Cells | move picture to back Aspose.Cells C# | Aspose.Cells insert picture adjust Z-order

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The sample creates a workbook, inserts a JPEG as a picture anchored at cell B2, adds a rectangle shape, then calls picture.ToFrontOrBack(-1) to send the picture to the back of the Z‑order, and finally saves the file as an XLSX workbook.
class Program
{
    static void Main()
    {
        // Path to the image file that will be inserted as a picture.
        // Ensure that this file exists in the same directory as the executable
        // or provide a full absolute path.
        string imagePath = "sample.jpg";

        if (!File.Exists(imagePath))
        {
            Console.WriteLine($"Error: Image file '{imagePath}' was not found.");
            Console.WriteLine("Place a valid image file at the specified location and rerun the program.");
            return;
        }

        try
        {
            // Create a new workbook and get the first worksheet.
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Add the picture to the worksheet.
            // The picture will be anchored to cell B2 (row index 1, column index 1).
            int pictureIndex = worksheet.Pictures.Add(1, 1, imagePath);
            Picture picture = worksheet.Pictures[pictureIndex];
            Console.WriteLine($"Picture added at index {pictureIndex} (cell B2).");

            // Add a second shape (a rectangle) so we can see the Z‑order effect.
            // This rectangle is placed lower on the sheet (row 5, column 5).
            Shape rectangle = worksheet.Shapes.AddRectangle(5, 5, 0, 0, 150, 100);
            Console.WriteLine("Rectangle shape added.");

            // Send the picture to the back of the Z‑order.
            // According to the API, a negative value moves the shape to the back.
            picture.ToFrontOrBack(-1);
            Console.WriteLine("Picture sent to the back of the worksheet (Z‑order).");

            // Save the workbook to disk.
            string outputFile = "PictureBackDemo.xlsx";
            workbook.Save(outputFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully as '{outputFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An unexpected error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
