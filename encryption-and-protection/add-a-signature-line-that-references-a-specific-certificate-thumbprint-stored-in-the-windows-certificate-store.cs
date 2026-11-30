// Title: Create an Excel signature line and apply a digital signature from a Windows certificate store thumbprint using Aspose.Cells for .NET
// Common Searches: how to add a signature line to an Excel file with Aspose.Cells and sign it using a certificate thumbprint | Aspose.Cells C# retrieve X509Certificate2 by thumbprint from CurrentUser\My store for digital signing | set digital signature on a workbook using Aspose.Cells SetDigitalSignature method and a Windows store certificate | C# insert a signature line shape and link it to a digital signature in Aspose.Cells | sign an .xlsx file with a specific certificate thumbprint using Aspose.Cells for .NET
// Tags: Aspose.Cells add signature line shape | Aspose.Cells digital signature with X509Certificate2 | retrieve certificate by thumbprint from Windows store C# | SetDigitalSignature method Aspose.Cells | sign Excel workbook using Windows certificate thumbprint

using System;
using System.IO;
using System.Linq;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.DigitalSignatures;

namespace AsposeCellsSignatureLineDemo
{
    // The example creates a new Excel workbook, adds a signature line shape, retrieves an X509Certificate2 from the CurrentUser\My certificate store using a provided thumbprint, creates a DigitalSignature linked to the signature line, adds it to a DigitalSignatureCollection, applies the collection to the workbook with SetDigitalSignature, and saves the signed file as SignedWorkbook.xlsx.
    class Program
    {
        // Replace this with the thumbprint of the certificate you want to use.
        // Thumbprint should be a hex string without spaces, e.g. "3A5F7C9E2D4B6A8C9D0E1F2A3B4C5D6E7F8A9B0C"
        private const string CertificateThumbprint = "YOUR_CERTIFICATE_THUMBPRINT_HERE";

        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Demo";

                // Add some sample content.
                sheet.Cells["A1"].PutValue("Document requiring a digital signature");
                sheet.Cells["A2"].PutValue("Signed by the certificate with thumbprint: " + CertificateThumbprint);

                // 2. Create a SignatureLine object and configure it.
                SignatureLine signatureLine = new SignatureLine
                {
                    Id = Guid.NewGuid(),
                    Instructions = "Please sign here",
                    IsLine = true,
                    ShowSignedDate = true,
                    AllowComments = true
                };

                // Add the signature line shape to the worksheet.
                // Parameters: top row index, left column index, signature line object.
                Picture signaturePicture = sheet.Shapes.AddSignatureLine(5, 1, signatureLine);

                // 3. Retrieve the certificate from the Windows certificate store using the thumbprint.
                X509Certificate2 signingCertificate = GetCertificateFromStore(CertificateThumbprint);
                if (signingCertificate == null)
                {
                    Console.WriteLine($"Certificate with thumbprint '{CertificateThumbprint}' was not found in the CurrentUser\\My store.");
                    return;
                }

                // 4. Create a DigitalSignature object using the certificate.
                DigitalSignature digitalSignature = new DigitalSignature(
                    signingCertificate,
                    "Approved by corporate policy",
                    DateTime.Now)
                {
                    Id = signatureLine.Id // Link the digital signature to the signature line.
                };

                // 5. Add the digital signature to a collection and apply it to the workbook.
                DigitalSignatureCollection signatureCollection = new DigitalSignatureCollection();
                signatureCollection.Add(digitalSignature);
                workbook.SetDigitalSignature(signatureCollection);

                // 6. Save the signed workbook.
                string outputPath = Path.Combine(Environment.CurrentDirectory, "SignedWorkbook.xlsx");
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved and signed successfully at: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <param name="thumbprint">The certificate thumbprint (hex string, case‑insensitive, spaces ignored).</param>
        /// <returns>The matching X509Certificate2 or null if not found.</returns>
        private static X509Certificate2 GetCertificateFromStore(string thumbprint)
        {
            if (string.IsNullOrWhiteSpace(thumbprint))
                return null;

            // Normalize thumbprint: remove spaces and make uppercase.
            string normalizedThumbprint = thumbprint.Replace(" ", string.Empty).ToUpperInvariant();

            using (X509Store store = new X509Store(StoreName.My, StoreLocation.CurrentUser))
            {
                store.Open(OpenFlags.ReadOnly);
                X509Certificate2Collection found = store.Certificates.Find(
                    X509FindType.FindByThumbprint,
                    normalizedThumbprint,
                    validOnly: false);

                return found.OfType<X509Certificate2>().FirstOrDefault();
            }
        }
    }
}
