// Title: How to add a signature line and XAdES digital signature to an Excel workbook with Aspose.Cells for .NET (C#)
// Common Searches: aspnet add signature line to Excel file using Aspose.Cells | c# sign xlsx with XAdES certificate using Aspose.Cells | embed visual signature image in Excel workbook with Aspose.Cells digital signature | load PFX certificate and apply digital signature to workbook via Aspose.Cells API | verify XAdES digital signature in signed Excel file using Aspose.Cells
// Tags: Aspose.Cells digital signature collection API | C# workbook signing with PFX certificate | Excel XAdES signing using Aspose.Cells | Add visual signature image to Excel with Aspose.Cells | SetDigitalSignature method usage Aspose.Cells

using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.DigitalSignatures;

namespace AsposeCellsSignatureDemo
{
    // The example loads or creates a Workbook, inserts a placeholder picture, configures a SignatureLine object, loads a PFX certificate, creates a DigitalSignature set to XAdES type (optionally attaching a visual image), links the signature to the placeholder via its Id, adds the signature to a DigitalSignatureCollection, applies the collection to the workbook with SetDigitalSignature, saves the signed file, and demonstrates reading back the signatures to display their properties.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust these to point to real files on your machine
            string sourceWorkbookPath = "Template.xlsx";          // Input workbook (can be empty or existing)
            string signedWorkbookPath = "SignedWorkbook.xlsx";    // Output workbook after signing
            string certificatePath = "certificate.pfx";          // PFX file containing private key
            string certificatePassword = "yourPassword";         // Password for the PFX file
            string signatureImagePath = "signature.png";         // Optional image for the digital signature

            try
            {
                // -------------------------------------------------
                // 1. Create or load a workbook
                // -------------------------------------------------
                Workbook workbook;
                if (File.Exists(sourceWorkbookPath))
                {
                    workbook = new Workbook(sourceWorkbookPath);
                }
                else
                {
                    workbook = new Workbook();
                    workbook.Worksheets[0].Name = "Sheet1";
                }

                Worksheet sheet = workbook.Worksheets[0];

                // -------------------------------------------------
                // 2. Insert a picture that will host the signature line
                // -------------------------------------------------
                // Add a placeholder picture (can be a transparent PNG or any image)
                int pictureIndex = sheet.Pictures.Add(2, 1, signatureImagePath);
                Picture picture = sheet.Pictures[pictureIndex];

                // -------------------------------------------------
                // 3. Create and configure a SignatureLine object
                // -------------------------------------------------
                SignatureLine sigLine = new SignatureLine
                {
                    Signer = "John Doe",
                    Title = "Chief Financial Officer",
                    Email = "john.doe@example.com",
                    Id = Guid.NewGuid(),
                    ProviderId = Guid.NewGuid(),
                    IsLine = true,
                    AllowComments = true,
                    ShowSignedDate = true,
                    Instructions = "Please sign here."
                };

                // Attach the signature line to the picture
                picture.SignatureLine = sigLine;

                // -------------------------------------------------
                // 4. Prepare the digital signature (XAdES)
                // -------------------------------------------------
                if (!File.Exists(certificatePath))
                {
                    throw new FileNotFoundException($"Certificate file not found: {certificatePath}");
                }

                // Load the certificate (contains private key)
                X509Certificate2 cert = new X509Certificate2(certificatePath, certificatePassword, X509KeyStorageFlags.MachineKeySet);

                // Create the DigitalSignature object using the certificate constructor
                DigitalSignature digitalSignature = new DigitalSignature(cert, "Approved by John Doe", DateTime.Now);

                // Set XAdES type to enable XML Advanced Electronic Signature
                digitalSignature.XAdESType = XAdESType.XAdES;

                // Optionally attach an image that will appear as the visual representation of the signature
                if (File.Exists(signatureImagePath))
                {
                    digitalSignature.Image = File.ReadAllBytes(signatureImagePath);
                }

                // Link the digital signature with the signature line via the Id property
                digitalSignature.Id = sigLine.Id;

                // -------------------------------------------------
                // 5. Add the signature to a collection and apply to the workbook
                // -------------------------------------------------
                DigitalSignatureCollection signatureCollection = new DigitalSignatureCollection();
                signatureCollection.Add(digitalSignature);

                // Apply the digital signature collection to the workbook
                workbook.SetDigitalSignature(signatureCollection);

                // -------------------------------------------------
                // 6. Save the signed workbook
                // -------------------------------------------------
                workbook.Save(signedWorkbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook successfully signed and saved to: {signedWorkbookPath}");

                // -------------------------------------------------
                // 7. Verify the signature (optional, demonstrates reading back)
                // -------------------------------------------------
                Workbook signedWorkbook = new Workbook(signedWorkbookPath);
                DigitalSignatureCollection readSignatures = signedWorkbook.GetDigitalSignature();

                foreach (DigitalSignature ds in readSignatures)
                {
                    Console.WriteLine("----- Signature Details -----");
                    Console.WriteLine($"Comments      : {ds.Comments}");
                    Console.WriteLine($"Signer Id     : {ds.Id}");
                    Console.WriteLine($"Sign Time     : {ds.SignTime}");
                    Console.WriteLine($"Is Valid      : {ds.IsValid}");
                    Console.WriteLine($"XAdES Type    : {ds.XAdESType}");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during the signing process:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
