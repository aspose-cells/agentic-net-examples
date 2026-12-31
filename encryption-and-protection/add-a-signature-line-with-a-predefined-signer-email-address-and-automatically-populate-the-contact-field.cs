using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace SignatureLineDemo
{
    class Program
    {
        // Predefined signer email address
        private const string SignerEmail = "john.doe@example.com";

        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Create and configure the signature line
                SignatureLine signatureLine = new SignatureLine
                {
                    // Set the signer name (you can customize as needed)
                    Signer = "John Doe",

                    // Populate the email field with the predefined address
                    Email = SignerEmail,

                    // Automatically populate a contact-like field.
                    // Aspose.Cells does not have a dedicated "Contact" property,
                    // so we use the Title property to store contact information.
                    Title = $"Contact: {SignerEmail}",

                    // Optional but useful properties
                    IsLine = true,
                    AllowComments = true,
                    ShowSignedDate = true,
                    Instructions = "Please sign here after reviewing the document."
                };

                // Add the signature line to the worksheet.
                // Parameters: upper left row, upper left column (zero‑based), signature line object.
                // Placing it at cell B2 (row 1, column 1).
                Shape signatureShape = worksheet.Shapes.AddSignatureLine(1, 1, signatureLine);

                // Optionally adjust the size of the signature line shape
                signatureShape.Width = 200;   // pixels
                signatureShape.Height = 50;   // pixels

                // Save the workbook
                string outputPath = "SignatureLineWithContact.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Signature line added successfully. Workbook saved to '{outputPath}'.");
                Console.WriteLine($"Signer: {signatureLine.Signer}");
                Console.WriteLine($"Email: {signatureLine.Email}");
                Console.WriteLine($"Title (used as contact): {signatureLine.Title}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the signature line:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}