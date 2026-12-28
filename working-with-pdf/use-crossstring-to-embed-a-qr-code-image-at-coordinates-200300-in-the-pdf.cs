using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        try
        {
            // Path to the QR code image file (must exist in the same folder as the executable)
            const string qrImagePath = "qr.png";

            if (!File.Exists(qrImagePath))
            {
                Console.WriteLine($"Error: QR code image file not found at path \"{qrImagePath}\".");
                return;
            }

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Load the QR code image into a stream and add it to the worksheet
            using (FileStream qrStream = new FileStream(qrImagePath, FileMode.Open, FileAccess.Read))
            {
                // Add the picture; Add returns the picture index
                int pictureIndex = sheet.Pictures.Add(0, 0, qrStream);
                Picture picture = sheet.Pictures[pictureIndex];

                // Ensure the picture does not move/size with cells
                picture.Placement = PlacementType.FreeFloating;

                // Set a reasonable size for the QR code (e.g., 150x150 points)
                picture.Width = 150;
                picture.Height = 150;

                // Position the picture at absolute coordinates (200, 300) on the page
                picture.Left = 200; // X coordinate (horizontal)
                picture.Top = 300;  // Y coordinate (vertical)
            }

            // Save the workbook as a PDF. The picture will be rendered at the specified coordinates.
            const string outputPdf = "output.pdf";
            workbook.Save(outputPdf, SaveFormat.Pdf);

            Console.WriteLine($"PDF successfully created: {outputPdf}");
            Console.WriteLine("QR code image embedded at coordinates (200, 300).");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}