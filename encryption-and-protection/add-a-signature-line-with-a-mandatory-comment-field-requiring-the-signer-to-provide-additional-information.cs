// Title: Create an Excel signature line with a mandatory comment field using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add signature line that requires a comment | How to enforce comments on an Excel signature line with Aspose.Cells .NET | Set AllowComments true for signature line in Aspose.Cells workbook | Add a stamp signature line with mandatory comment using Aspose.Cells C# | Create signature line with required comment box in Excel via Aspose.Cells API
// Tags: Aspose.Cells AddSignatureLine mandatory comments | C# AllowComments property signature line | Excel signature line stamp type Aspose.Cells | Configure signature line properties Aspose.Cells | Save workbook with signature line Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace SignatureLineWithMandatoryComment
{
    // The example creates a new Excel workbook, defines a SignatureLine with signer details, enables the mandatory comment box by setting AllowComments to true, configures visual and metadata properties (IsLine, ShowSignedDate, Instructions, Stamp type), adds the line to the worksheet using AddSignatureLine, adjusts its size, and saves the file as SignatureLineWithMandatoryComment.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting workbook will be saved
            string outputPath = "SignatureLineWithMandatoryComment.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Create a SignatureLine object and configure its properties
                SignatureLine signatureLine = new SignatureLine
                {
                    // Basic signer information
                    Signer = "John Doe",
                    Title = "Project Manager",
                    Email = "john.doe@example.com",

                    // Make the line visible in the sheet
                    IsLine = true,

                    // Require the signer to add comments (mandatory comment field)
                    AllowComments = true,

                    // Show the date when the signature is applied
                    ShowSignedDate = true,

                    // Instructions displayed to the signer
                    Instructions = "Please sign and add your comments in the comment box.",

                    // Unique identifiers (use new GUIDs for demonstration)
                    Id = Guid.NewGuid(),
                    ProviderId = new Guid("000CD6A4-0000-0000-C000-000000000046"), // Standard Microsoft provider for stamp signatures
                    SignatureLineType = SignatureType.Stamp
                };

                // Add the signature line to the worksheet.
                // The AddSignatureLine method returns a Picture object that represents the visual signature line.
                // Parameters: upper left row, upper left column, the SignatureLine object.
                Picture picture = worksheet.Shapes.AddSignatureLine(2, 2, signatureLine);

                // Optionally adjust the size of the picture (signature line) for better appearance
                picture.Width = 200;   // width in pixels
                picture.Height = 50;   // height in pixels

                // Save the workbook to the specified file
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Signature line added with mandatory comment field (AllowComments = true).");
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
