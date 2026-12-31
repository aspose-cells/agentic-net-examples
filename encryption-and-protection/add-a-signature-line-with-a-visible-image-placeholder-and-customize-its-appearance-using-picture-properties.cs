using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace SignatureLineWithImagePlaceholder
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust these to point to real files on your machine.
            string placeholderImagePath = "placeholder.png";   // Visible image that will act as the placeholder.
            string outputPath = "SignatureLineResult.xlsx";

            // Verify that the placeholder image exists.
            if (!File.Exists(placeholderImagePath))
            {
                Console.WriteLine($"Error: Placeholder image not found at \"{placeholderImagePath}\".");
                Console.WriteLine("Please place a valid image file at the specified location and rerun the program.");
                return;
            }

            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Add the picture that will serve as the visible placeholder for the signature line.
                //    The picture is added at cell B2 (row index 1, column index 1).
                int pictureIndex = worksheet.Pictures.Add(1, 1, placeholderImagePath);
                Picture picture = worksheet.Pictures[pictureIndex];

                // 3. Customize the picture's appearance.
                picture.BorderLineColor = Color.DarkBlue;   // Set border color.
                picture.BorderWeight = 2;                  // Border thickness in points.
                picture.Height = 80;                       // Height in pixels.
                picture.Width = 250;                       // Width in pixels.
                picture.AlternativeText = "Signature placeholder image";
                picture.DisplayAsIcon = false;             // Ensure the picture is shown, not as an icon.

                // 4. Create and configure the signature line object.
                SignatureLine signatureLine = new SignatureLine
                {
                    Signer = "John Doe",
                    Title = "Chief Financial Officer",
                    Email = "john.doe@example.com",
                    Id = Guid.NewGuid(),
                    ProviderId = Guid.NewGuid(),
                    IsLine = true,               // Show a line under the signature.
                    AllowComments = true,
                    ShowSignedDate = true,
                    Instructions = "Please sign here."
                };

                // 5. Attach the signature line to the picture.
                picture.SignatureLine = signatureLine;

                // 6. Save the workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}