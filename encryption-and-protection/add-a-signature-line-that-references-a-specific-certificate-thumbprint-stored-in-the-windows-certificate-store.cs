using System;
using System.IO;
using System.Linq;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.DigitalSignatures;
using Aspose.Cells.Drawing;

namespace AsposeCellsSignatureLineDemo
{
    class Program
    {
        /// <summary>
        /// Entry point. Adds a signature line to a workbook and signs it using a certificate
        /// identified by its thumbprint in the Windows certificate store.
        /// </summary>
        static void Main(string[] args)
        {
            // ----- Configuration -------------------------------------------------
            // Replace this thumbprint with the actual thumbprint of the certificate you want to use.
            const string certificateThumbprint = "YOUR_CERTIFICATE_THUMBPRINT_HERE";

            // Output file path
            string outputPath = Path.Combine(Environment.CurrentDirectory, "SignedWorkbook.xlsx");
            // ---------------------------------------------------------------------

            // 1. Retrieve the certificate from the CurrentUser\My store by thumbprint.
            X509Certificate2 certificate = GetCertificateFromStore(certificateThumbprint);
            if (certificate == null)
            {
                Console.WriteLine($"Error: Certificate with thumbprint '{certificateThumbprint}' was not found in the CurrentUser\\My store.");
                return;
            }

            try
            {
                // 2. Create a new workbook and add some sample data.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Demo";
                sheet.Cells["A1"].PutValue("Document signed with a signature line referencing a certificate thumbprint.");

                // 3. Create a SignatureLine object and configure its properties.
                Guid signatureGuid = Guid.NewGuid();
                SignatureLine signatureLine = new SignatureLine
                {
                    Id = signatureGuid,
                    Signer = Environment.UserName,
                    Title = $"Signed by {Environment.UserName}",
                    IsLine = true,
                    AllowComments = true,
                    ShowSignedDate = true
                };

                // 4. Add the signature line shape to the worksheet.
                // The method takes row, column, and the SignatureLine object.
                Picture sigPicture = sheet.Shapes.AddSignatureLine(2, 0, signatureLine);
                // Adjust size (pixels) as needed.
                sigPicture.Width = 300;
                sigPicture.Height = 100;

                // 5. Build the digital signature using the certificate.
                DigitalSignature digitalSignature = new DigitalSignature(
                    certificate,
                    "Approved by " + Environment.UserName,
                    DateTime.UtcNow)
                {
                    Id = signatureGuid,
                    Comments = "Signed using certificate thumbprint: " + certificateThumbprint
                };

                // 6. Add the digital signature to the workbook.
                DigitalSignatureCollection signatureCollection = new DigitalSignatureCollection();
                signatureCollection.Add(digitalSignature);
                workbook.SetDigitalSignature(signatureCollection);

                // 7. Save the signed workbook.
                string outputDir = Path.GetDirectoryName(outputPath);
                if (string.IsNullOrEmpty(outputDir))
                {
                    outputDir = Environment.CurrentDirectory;
                }

                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook successfully saved and signed at: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }

        /// <summary>
        /// Retrieves an X509Certificate2 from the CurrentUser\My store using a thumbprint.
        /// </summary>
        /// <param name="thumbprint">The certificate thumbprint (case‑insensitive, spaces ignored).</param>
        /// <returns>The matching certificate, or null if not found.</returns>
        private static X509Certificate2 GetCertificateFromStore(string thumbprint)
        {
            if (string.IsNullOrWhiteSpace(thumbprint))
                return null;

            // Normalize thumbprint (remove spaces, make uppercase)
            string normalizedThumbprint = thumbprint.Replace(" ", string.Empty).ToUpperInvariant();

            using (X509Store store = new X509Store(StoreName.My, StoreLocation.CurrentUser))
            {
                try
                {
                    store.Open(OpenFlags.ReadOnly);
                    X509Certificate2Collection found = store.Certificates.Find(
                        X509FindType.FindByThumbprint,
                        normalizedThumbprint,
                        validOnly: false);

                    return found.OfType<X509Certificate2>().FirstOrDefault();
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error accessing certificate store: {ex.Message}");
                    return null;
                }
                finally
                {
                    store.Close();
                }
            }
        }
    }
}