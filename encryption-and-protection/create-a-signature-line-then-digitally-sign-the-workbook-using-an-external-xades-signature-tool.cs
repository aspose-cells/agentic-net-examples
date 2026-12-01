// Title: Create a signature line in an Excel worksheet and apply an XAdES digital signature using Aspose.Cells for .NET (C#)
// Common Searches: how to add a signature line to an Excel worksheet using Aspose.Cells C# | sign an Excel file with XAdES certificate using Aspose.Cells .NET | Aspose.Cells C# example for inserting a picture‑based signature line | apply external XAdES digital signature to a workbook with Aspose.Cells | verify XAdES signature in an Excel workbook using Aspose.Cells C#
// Tags: Aspose.Cells create signature line picture | XAdES digital signature Aspose.Cells .NET | C# attach external PFX certificate to Excel workbook | set digital signature collection workbook Aspose.Cells | verify XAdES signature Aspose.Cells C#

using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.DigitalSignatures;
using Aspose.Cells.Drawing;

namespace AsposeCellsSignatureDemo
{
    // The sample creates a new workbook, adds sample data, inserts an empty picture at cell A11 and attaches a configured SignatureLine object to it. It then loads a PFX certificate, creates a DigitalSignature with XAdES type, links it to the signature line via matching GUIDs, adds the signature to a DigitalSignatureCollection, and applies the collection to the workbook. The signed workbook is saved, reloaded, and its digital signatures are enumerated to display comments, signing time, validity, XAdES type, and signature ID.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // Configuration – adjust these paths/passwords to match your environment
            // -----------------------------------------------------------------
            const string workbookPath = "WorkbookWithSignatureLine.xlsx";   // output workbook that will contain the signature line
            const string signedWorkbookPath = "WorkbookSignedXAdES.xlsx"; // final signed workbook
            const string certificatePath = "certificate.pfx";              // PFX file containing the signing certificate
            const string certificatePassword = "yourPfxPassword";          // password for the PFX file
            const string signatureComments = "Approved by external XAdES tool";
            // -----------------------------------------------------------------

            try
            {
                // -------------------------------------------------------------
                // 1. Create a new workbook (or load an existing one)
                // -------------------------------------------------------------
                Workbook workbook = new Workbook(); // creates a new empty workbook
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // Add some sample data so the workbook is not empty
                sheet.Cells["A1"].PutValue("Invoice");
                sheet.Cells["A2"].PutValue("Date");
                sheet.Cells["B2"].PutValue(DateTime.Today.ToShortDateString());
                sheet.Cells["A4"].PutValue("Item");
                sheet.Cells["B4"].PutValue("Price");
                sheet.Cells["A5"].PutValue("Widget");
                sheet.Cells["B5"].PutValue(19.99);
                sheet.Cells["A6"].PutValue("Gadget");
                sheet.Cells["B6"].PutValue(29.99);
                sheet.Cells["A8"].PutValue("Total");
                sheet.Cells["B8"].Formula = "=SUM(B5:B6)";

                // -------------------------------------------------------------
                // 2. Insert a signature line (as a picture with a SignatureLine object)
                // -------------------------------------------------------------
                // Add an empty picture at row 10, column 0 (cell A11) – size 200x50 pixels
                int pictureIndex = sheet.Pictures.Add(10, 0, (string)null);
                Picture signaturePicture = sheet.Pictures[pictureIndex];

                // Create and configure the SignatureLine object
                SignatureLine sigLine = new SignatureLine
                {
                    Signer = "John Doe",
                    Title = "Finance Manager",
                    Email = "john.doe@example.com",
                    Id = Guid.NewGuid(),               // Unique identifier for this line
                    ProviderId = Guid.NewGuid(),       // Provider identifier (can be left as new Guid)
                    IsLine = true,
                    AllowComments = true,
                    ShowSignedDate = true,
                    Instructions = "Please sign here to approve the document."
                };

                // Attach the signature line to the picture
                signaturePicture.SignatureLine = sigLine;

                // Save the workbook that now contains the signature line (optional, but useful for inspection)
                workbook.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook with signature line saved to '{workbookPath}'.");

                // -------------------------------------------------------------
                // 3. Prepare the digital signature (XAdES) using the external certificate
                // -------------------------------------------------------------
                if (!File.Exists(certificatePath))
                {
                    throw new FileNotFoundException($"Certificate file not found: {certificatePath}");
                }

                byte[] certData = File.ReadAllBytes(certificatePath);

                // Create the DigitalSignature object (BouncyCastle implementation)
                DigitalSignature digitalSignature = new DigitalSignature(
                    certData,
                    certificatePassword,
                    signatureComments,
                    DateTime.UtcNow);

                // Set the XAdES type to enable XAdES signing
                digitalSignature.XAdESType = XAdESType.XAdES;

                // Link the digital signature to the signature line by using the same GUID
                digitalSignature.Id = sigLine.Id;

                // -------------------------------------------------------------
                // 4. Attach the digital signature to the workbook
                // -------------------------------------------------------------
                DigitalSignatureCollection signatureCollection = new DigitalSignatureCollection();
                signatureCollection.Add(digitalSignature);

                // Apply the digital signature collection to the workbook
                workbook.SetDigitalSignature(signatureCollection);

                // Save the signed workbook
                workbook.Save(signedWorkbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook signed with XAdES saved to '{signedWorkbookPath}'.");

                // -------------------------------------------------------------
                // 5. Verify the signature (read back and display information)
                // -------------------------------------------------------------
                Workbook signedWorkbook = new Workbook(signedWorkbookPath);
                DigitalSignatureCollection retrievedSignatures = signedWorkbook.GetDigitalSignature();

                Console.WriteLine("\n--- Retrieved Digital Signatures ---");
                foreach (DigitalSignature ds in retrievedSignatures)
                {
                    Console.WriteLine($"Comments      : {ds.Comments}");
                    Console.WriteLine($"Sign Time (UTC): {ds.SignTime:u}");
                    Console.WriteLine($"Is Valid      : {ds.IsValid}");
                    Console.WriteLine($"XAdES Type    : {ds.XAdESType}");
                    Console.WriteLine($"Signature Id  : {ds.Id}");
                    Console.WriteLine(new string('-', 40));
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
