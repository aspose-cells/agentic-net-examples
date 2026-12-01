// Title: Create a signature line with a custom label and expose it via a custom document property in an Excel file using Aspose.Cells for .NET
// Common Searches: how to add a custom title to a signature line in Aspose.Cells C# | set a custom document property for a signature label in an Excel workbook with Aspose.Cells | attach a signature line to a picture and show its label in Excel properties using Aspose.Cells | Aspose.Cells create signature line with custom label and custom property | C# add placeholder image and signature line to worksheet with Aspose.Cells
// Tags: Aspose.Cells signature line title | picture-based signature line Aspose.Cells | Aspose.Cells custom workbook property | placeholder image insertion Aspose.Cells | save workbook with signature line Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace SignatureLineDemo
{
    // The example creates a new workbook, inserts a 1x1 PNG placeholder image, attaches a SignatureLine object with a custom Title label, adds a matching custom document property, sets the workbook title, and saves the file as an XLSX using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "SignatureLineWithLabel.xlsx";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Add a placeholder picture (a 1x1 PNG) to the worksheet
                using (MemoryStream pictureStream = GetPlaceholderImageStream())
                {
                    int pictureIndex = worksheet.Pictures.Add(1, 1, pictureStream);
                    Picture picture = worksheet.Pictures[pictureIndex];

                    // 3. Create and configure the SignatureLine object
                    SignatureLine signatureLine = new SignatureLine
                    {
                        Title = "Approved By: John Doe", // custom label
                        Signer = "John Doe",
                        Email = "john.doe@example.com",
                        Instructions = "Please sign this document.",
                        IsLine = true,
                        AllowComments = true,
                        ShowSignedDate = true
                    };

                    // Assign the signature line to the picture
                    picture.SignatureLine = signatureLine;
                }

                // 4. Add a custom document property so the label appears in the properties panel
                workbook.CustomDocumentProperties.Add("SignatureLabel", "Approved By: John Doe");
                workbook.BuiltInDocumentProperties.Title = "Document with Signature Line";

                // 5. Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        // Returns a MemoryStream containing a minimal PNG image (1x1 pixel)
        private static MemoryStream GetPlaceholderImageStream()
        {
            const string base64Png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+XK0cAAAAASUVORK5CYII=";
            byte[] pngBytes = Convert.FromBase64String(base64Png);
            return new MemoryStream(pngBytes);
        }
    }
}
