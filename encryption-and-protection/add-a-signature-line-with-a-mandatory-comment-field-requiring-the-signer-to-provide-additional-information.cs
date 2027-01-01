// Title: Create a signature line with a mandatory comment field in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add signature line that requires user comment in Excel | How to enforce mandatory comments on an Excel signature line with Aspose.Cells | C# code to insert a stamp signature line with required comment using Aspose.Cells | Set AllowComments and custom instructions for a signature line in an Aspose.Cells workbook | AddSignatureLine with mandatory comment box in .xlsx via Aspose.Cells .NET
// Tags: Aspose.Cells AddSignatureLine with comment enforcement | C# stamp signature line in Excel workbook | SignatureLine AllowComments property usage | Custom instructions for Excel signature line | Configure signature line picture size Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace SignatureLineWithMandatoryComment
{
    // The example creates a new workbook, configures a SignatureLine object with signer details, enables comment enforcement by setting AllowComments and providing custom Instructions, shows the signed date, assigns IDs, selects the Stamp type, renders it as a line, adds it to a specific cell with AddSignatureLine, adjusts the picture dimensions, and saves the workbook as an .xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting workbook will be saved
            const string outputPath = "SignatureLineWithComment.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Create and configure the signature line
                SignatureLine signatureLine = new SignatureLine
                {
                    // Basic signer information
                    Signer = "John Doe",
                    Title = "Project Manager",
                    Email = "john.doe@example.com",

                    // Make comments mandatory by allowing them and providing clear instructions
                    AllowComments = true,
                    Instructions = "Please sign and add your comments in the comment box. Comments are required.",

                    // Show the date when the signature is applied
                    ShowSignedDate = true,

                    // Unique identifiers for the signature line and provider
                    Id = Guid.NewGuid(),
                    ProviderId = new Guid("000CD6A4-0000-0000-C000-000000000046"), // Standard stamp provider GUID

                    // Define the type of signature line (Stamp in this example)
                    SignatureLineType = SignatureType.Stamp,

                    // Indicate that this object should be rendered as a line
                    IsLine = true
                };

                // Add the signature line to the worksheet.
                // The AddSignatureLine method places the signature line at the specified cell location.
                // Row and column indices are zero‑based.
                int upperLeftRow = 2;      // Row 3 (zero‑based)
                int upperLeftColumn = 1;   // Column B (zero‑based)

                // The method returns a Picture object that represents the visual signature line.
                Picture signaturePicture = worksheet.Shapes.AddSignatureLine(upperLeftRow, upperLeftColumn, signatureLine);

                // Optionally adjust the size of the signature line picture
                signaturePicture.Width = 200;   // pixels
                signaturePicture.Height = 50;   // pixels

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Signature line added with mandatory comment instructions.");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.Error.WriteLine("An error occurred while creating the signature line:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
