// Title: Insert a PNG placeholder image, customize its appearance, and attach a signature line in an Excel workbook using Aspose.Cells for .NET
// Common Searches: how to add a PNG placeholder image to a worksheet and attach a signature line with Aspose.Cells C# | setting picture border color, weight, and size for a signature line in Aspose.Cells .NET | assigning a SignatureLine object to a worksheet picture in Aspose.Cells example | customizing signature line appearance with picture properties in C# Excel generation | creating a signature line with signer details and placeholder image using Aspose.Cells
// Tags: add picture placeholder to worksheet Aspose.Cells | customize picture border color and weight C# | set picture dimensions for signature line Aspose.Cells | configure SignatureLine properties programmatically Aspose.Cells | attach signature line to picture Excel Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example creates a new workbook, inserts a small PNG placeholder image into cell B2, customizes its border color, weight, height, and width, builds a SignatureLine with signer information, links the signature line to the picture, and saves the result as SignatureLineWithPlaceholder.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // 1. Prepare a simple PNG placeholder image (20x20 pixels)
            // ------------------------------------------------------------
            // This is a base64‑encoded PNG (a small gray square)
            const string base64Png = "iVBORw0KGgoAAAANSUhEUgAAABQAAAAUCAYAAACNiR0NAAAADUlEQVQ4T2NkYGD4DwABBAEAU6XK5wAAAABJRU5ErkJggg==";
            byte[] pngBytes = Convert.FromBase64String(base64Png);

            // ------------------------------------------------------------
            // 2. Add the picture (placeholder) to the worksheet at B2 (row 1, column 1)
            // ------------------------------------------------------------
            using (MemoryStream ms = new MemoryStream(pngBytes))
            {
                int pictureIndex = worksheet.Pictures.Add(1, 1, ms);
                Picture picture = worksheet.Pictures[pictureIndex];

                // ------------------------------------------------------------
                // 3. Customize picture appearance using picture properties
                // ------------------------------------------------------------
                picture.BorderLineColor = System.Drawing.Color.DarkBlue; // Border color
                picture.BorderWeight = 2;                                 // Border weight in points
                picture.Height = 60;                                      // Height in pixels
                picture.Width = 250;                                      // Width in pixels

                // ------------------------------------------------------------
                // 4. Create and configure a SignatureLine object
                // ------------------------------------------------------------
                SignatureLine signatureLine = new SignatureLine
                {
                    Signer = "John Doe",
                    Title = "Chief Executive Officer",
                    Email = "john.doe@example.com",
                    Id = Guid.NewGuid(),
                    ProviderId = Guid.NewGuid(),
                    IsLine = true,
                    AllowComments = true,
                    ShowSignedDate = true,
                    Instructions = "Please sign here."
                };

                // ------------------------------------------------------------
                // 5. Assign the signature line to the picture
                // ------------------------------------------------------------
                picture.SignatureLine = signatureLine;
            }

            // ------------------------------------------------------------
            // 6. Save the workbook
            // ------------------------------------------------------------
            string outputPath = "SignatureLineWithPlaceholder.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
