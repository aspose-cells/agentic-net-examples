// Title: Insert a signature line shape and password‑protect an Excel worksheet using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells insert signature line shape and lock sheet with password | How to add a digital signature line to an Excel worksheet using Aspose.Cells .NET | Example of Protect method with ProtectionType.All in Aspose.Cells C# | Saving a signed and password‑protected Excel file with Aspose.Cells | Aspose.Cells add signature line and set worksheet protection programmatically
// Tags: Aspose.Cells signature line insertion | Aspose.Cells worksheet password protection | C# Protect method ProtectionType.All example | Aspose.Cells save workbook as Xlsx

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace SignatureAndProtect
{
    // The C# program creates a new workbook, adds sample data, defines a SignatureLine with signer details, inserts it as a shape at row 2 column 0, positions the picture, then protects the first worksheet with the password "Secret123" using worksheet.Protect(ProtectionType.All, "", password) and saves the file as SignedAndProtected.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Add sample data
                worksheet.Cells["A1"].PutValue("Document");
                worksheet.Cells["B1"].PutValue("Signed");

                // Create and configure a signature line
                SignatureLine signatureLine = new SignatureLine
                {
                    Signer = "John Doe",
                    Title = "Manager",
                    Email = "john.doe@example.com",
                    IsLine = true,
                    AllowComments = true,
                    ShowSignedDate = true,
                    Instructions = "Please sign here"
                };

                // Insert the signature line into the worksheet (row 2, column 0)
                Picture picture = worksheet.Shapes.AddSignatureLine(2, 0, signatureLine);

                // Position the visual representation
                picture.Top = 100;   // pixels from the top
                picture.Left = 100;  // pixels from the left

                // Protect the worksheet with a password.
                // The overload requires the old password (empty for an unprotected sheet) and the new password.
                string password = "Secret123";
                worksheet.Protect(ProtectionType.All, "", password);

                // Save the workbook
                string outputPath = "SignedAndProtected.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Worksheet is protected with password: '{password}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
