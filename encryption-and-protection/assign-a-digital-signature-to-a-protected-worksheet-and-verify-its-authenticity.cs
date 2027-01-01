// Title: Add a digital signature to a password‑protected worksheet and verify it with Aspose.Cells for .NET
// Common Searches: how to digitally sign a password‑protected Excel worksheet using Aspose.Cells in C# | C# protect an Excel sheet with a password and attach a digital signature | retrieve and validate digital signatures from an Aspose.Cells workbook | create a self‑signed X509 certificate in .NET for signing Excel files | verify worksheet protection password after loading a signed workbook with Aspose.Cells
// Tags: Aspose.Cells digital signature workbook | protect worksheet with password Aspose.Cells | self‑signed X509 certificate generation .NET | verify digital signature Aspose.Cells | load signed Excel file C# | worksheet protection verification Aspose.Cells

using System;
using System.IO;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.DigitalSignatures;

namespace AsposeCellsDigitalSignatureDemo
{
    // The example creates a new workbook, protects its first worksheet with a password, generates an in‑memory self‑signed X509 certificate, adds a digital signature to the workbook, saves it as XLSX, then reloads the file to confirm the worksheet password and enumerate the attached digital signatures, displaying each signature's comments, timestamp, validity, and certificate subject.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "SignedProtectedWorkbook.xlsx";
            const string worksheetPassword = "SheetPass123";
            const string certPassword = "CertPass123";
            const string certSubject = "DemoCertificate";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "ProtectedSheet";

                // Add some sample data
                sheet.Cells["A1"].PutValue("This worksheet is protected and digitally signed.");

                // 2. Protect the worksheet with a password
                sheet.Protection.AllowDeletingColumn = false;
                sheet.Protection.AllowDeletingRow = false;
                sheet.Protection.AllowFormattingCell = false;
                sheet.Protection.Password = worksheetPassword;
                sheet.Protect(ProtectionType.All);
                Console.WriteLine("Worksheet protected with password.");

                // 3. Create a self‑signed X509 certificate in memory
                X509Certificate2 certificate = CreateSelfSignedCertificate(certSubject, certPassword);
                Console.WriteLine("Self‑signed certificate created.");

                // 4. Build a digital signature using the certificate
                DigitalSignature signature = new DigitalSignature(
                    certificate,
                    "Demo digital signature for protected worksheet",
                    DateTime.UtcNow);

                // 5. Attach the signature to the workbook
                DigitalSignatureCollection signatures = new DigitalSignatureCollection();
                signatures.Add(signature);
                workbook.SetDigitalSignature(signatures);
                Console.WriteLine("Digital signature attached to workbook.");

                // 6. Save the signed workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");

                // -----------------------------------------------------------------
                // Verification phase
                // -----------------------------------------------------------------

                // 7. Reload the workbook from disk (ensure the file exists)
                if (!File.Exists(outputPath))
                {
                    Console.WriteLine($"Error: The file '{outputPath}' was not found.");
                    return;
                }

                Workbook loadedWorkbook;
                try
                {
                    loadedWorkbook = new Workbook(outputPath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }

                Worksheet loadedSheet = loadedWorkbook.Worksheets[0];

                // 8. Verify worksheet protection password
                bool isPasswordCorrect = loadedSheet.Protection.VerifyPassword(worksheetPassword);
                Console.WriteLine($"Worksheet password verification result: {isPasswordCorrect}");

                // 9. Retrieve and inspect digital signatures
                DigitalSignatureCollection loadedSignatures = loadedWorkbook.GetDigitalSignature();

                if (loadedSignatures == null)
                {
                    Console.WriteLine("No digital signatures found in the loaded workbook.");
                }
                else
                {
                    bool anySignature = false;
                    foreach (DigitalSignature ds in loadedSignatures)
                    {
                        anySignature = true;
                        Console.WriteLine("----- Digital Signature Info -----");
                        Console.WriteLine($"Comments   : {ds.Comments}");
                        Console.WriteLine($"Signed on  : {ds.SignTime:u}");
                        Console.WriteLine($"Is Valid   : {ds.IsValid}");
                        Console.WriteLine($"Certificate Subject: {ds.Certificate?.Subject ?? "None"}");
                    }

                    if (!anySignature)
                    {
                        Console.WriteLine("No digital signatures found in the loaded workbook.");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static X509Certificate2 CreateSelfSignedCertificate(string subjectName, string password)
        {
            using (RSA rsa = RSA.Create(2048))
            {
                var request = new CertificateRequest(
                    $"CN={subjectName}",
                    rsa,
                    HashAlgorithmName.SHA256,
                    RSASignaturePadding.Pkcs1);

                // Basic constraints - not a CA
                request.CertificateExtensions.Add(
                    new X509BasicConstraintsExtension(false, false, 0, false));

                // Key usage - digital signature
                request.CertificateExtensions.Add(
                    new X509KeyUsageExtension(X509KeyUsageFlags.DigitalSignature, false));

                // Subject Key Identifier
                request.CertificateExtensions.Add(
                    new X509SubjectKeyIdentifierExtension(request.PublicKey, false));

                // Create the self‑signed certificate valid for one year
                DateTimeOffset notBefore = DateTimeOffset.UtcNow.AddDays(-1);
                DateTimeOffset notAfter = notBefore.AddYears(1);
                using (X509Certificate2 cert = request.CreateSelfSigned(notBefore, notAfter))
                {
                    // Export as PFX with the supplied password
                    byte[] pfxBytes = cert.Export(X509ContentType.Pfx, password);
                    // Re‑import to get a certificate that has a private key usable by Aspose
                    return new X509Certificate2(pfxBytes, password, X509KeyStorageFlags.Exportable);
                }
            }
        }
    }
}
