// Title: Insert a Signature Line with Predefined Signer Email into an Excel Worksheet using Aspose.Cells for .NET
// Common Searches: how to add a signature line with a predefined email address using Aspose.Cells in C# | Aspose.Cells .NET set contact information for an Excel signature line programmatically | insert signature line picture at cell B2 in an Excel workbook with Aspose.Cells | C# create and configure SignatureLine object for Excel file using Aspose.Cells | save Excel workbook containing a signature line as Xlsx with Aspose.Cells
// Tags: signature line insertion Aspose.Cells C# | configure signer email Excel signature Aspose.Cells | signature line graphic insertion Aspose.Cells | Excel workbook signature line creation .NET | populate contact field Aspose.Cells signature line

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace SignatureLineDemo
{
    // The example creates a new Workbook, defines a SignatureLine object with signer name, title, predefined email (john.doe@example.com) and other properties, adds it to cell B2 of the first worksheet via worksheet.Shapes.AddSignatureLine, verifies the picture was added, and saves the workbook as SignatureLineDemo.xlsx.
    class Program
    {
        // Predefined signer email address
        private const string SignerEmail = "john.doe@example.com";

        static void Main(string[] args)
        {
            try
            {
                // Create a new empty workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Create and populate a SignatureLine object
                SignatureLine signatureLine = new SignatureLine
                {
                    Signer = "John Doe",
                    Title = "Project Manager",
                    Email = SignerEmail,
                    Id = Guid.NewGuid(),
                    IsLine = true,
                    AllowComments = true,
                    ShowSignedDate = true,
                    Instructions = "Please sign this document to confirm approval."
                };

                // Add the signature line to the worksheet at cell B2 (row 1, column 1)
                // AddSignatureLine returns a Picture object that contains the signature line.
                Picture signaturePicture = worksheet.Shapes.AddSignatureLine(1, 1, signatureLine);

                // Verify that the picture was added
                if (signaturePicture != null)
                {
                    Console.WriteLine("Signature line added successfully at B2.");
                }
                else
                {
                    Console.WriteLine("Failed to add the signature line to the worksheet.");
                }

                // Save the workbook
                string outputPath = "SignatureLineDemo.xlsx";
                try
                {
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to '{outputPath}'.");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine("Error saving the workbook:");
                    Console.WriteLine(saveEx.Message);
                }
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.WriteLine("An error occurred while creating the signature line:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
