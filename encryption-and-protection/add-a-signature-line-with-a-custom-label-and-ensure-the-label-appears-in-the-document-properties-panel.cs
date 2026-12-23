// Title: Add a custom label to a signature line and store it as an Excel custom document property using Aspose.Cells for .NET (C#)
// Common Searches: how to add a custom label to a signature line using Aspose.Cells in C# | store signature line label in Excel custom document properties with Aspose.Cells .NET | create a transparent placeholder picture for a signature line in Aspose.Cells | retrieve custom document property value after saving a workbook with Aspose.Cells | configure signer, title, and email for a signature line in Aspose.Cells C# example
// Tags: signature line custom label Aspose.Cells | Excel custom document property C# Aspose.Cells | transparent placeholder picture for signature line | configure signature line signer details Aspose.Cells | save workbook with custom property .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace SignatureLineWithLabelDemo
{
    // The example creates a new workbook, adds a transparent placeholder picture, configures a SignatureLine with signer information, assigns it to the picture, adds a custom document property named "SignatureLabel" containing the label text, saves the file as XLSX, reloads it to verify the custom property, and outputs both the custom and built‑in title properties.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output Excel file
            string outputPath = "SignatureLineWithCustomLabel.xlsx";

            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // 1. Add a placeholder picture that will host the signature line.
            //    The picture can be empty (null stream) – Aspose.Cells will
            //    create a transparent placeholder.
            // ------------------------------------------------------------
            int pictureIndex = worksheet.Pictures.Add(2, 2, (string)null);
            Picture picture = worksheet.Pictures[pictureIndex];

            // ------------------------------------------------------------
            // 2. Create and configure the SignatureLine object.
            // ------------------------------------------------------------
            SignatureLine signatureLine = new SignatureLine
            {
                Signer = "John Doe",
                Title = "Chief Executive Officer",
                Email = "john.doe@example.com",
                Id = Guid.NewGuid(),
                ProviderId = Guid.NewGuid(),
                IsLine = true,               // Render as a line (not a picture)
                AllowComments = true,
                ShowSignedDate = true,
                Instructions = "Please sign the document."
            };

            // Assign the signature line to the picture
            picture.SignatureLine = signatureLine;

            // ------------------------------------------------------------
            // 3. Add a custom document property that stores the label.
            //    This property will be visible in the Document Properties
            //    panel (File → Info → Properties → Advanced Properties).
            // ------------------------------------------------------------
            const string customPropertyName = "SignatureLabel";
            const string customPropertyValue = "Approved by John Doe";

            // Ensure the CustomDocumentProperties collection exists
            // (Aspose.Cells always provides it)
            workbook.CustomDocumentProperties.Add(customPropertyName, customPropertyValue);

            // ------------------------------------------------------------
            // 4. Save the workbook
            // ------------------------------------------------------------
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");

            // ------------------------------------------------------------
            // 5. Verify that the custom property is present by reloading the file
            // ------------------------------------------------------------
            Workbook loadedWorkbook = new Workbook(outputPath);
            var loadedProperty = loadedWorkbook.CustomDocumentProperties[customPropertyName];
            Console.WriteLine($"Custom Property '{customPropertyName}' = '{loadedProperty.Value}'");

            // Optional: display built‑in properties to show they are untouched
            Console.WriteLine($"Built‑in Title: {loadedWorkbook.BuiltInDocumentProperties.Title}");
        }
    }
}
