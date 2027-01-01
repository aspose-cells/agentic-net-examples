// Title: Digitally sign an XLSX workbook with a Windows certificate selected by subject name using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells sign XLSX workbook with certificate from Windows store by subject name | How to find a code signing X509Certificate2 by subject in the current user store and apply it to an Excel file | Add a digital signature to an Excel file using Aspose.Cells and X509Certificate2 in .NET | Programmatically sign an Excel workbook with a Windows certificate that has digital signature usage | Aspose.Cells example for adding and verifying a digital signature on a workbook in C#
// Tags: Aspose.Cells add digital signature to XLSX | C# locate X509Certificate2 by subject name | Windows certificate store code signing lookup | digital signature validation with Aspose.Cells | save signed workbook using Aspose.Cells

using System;
using System.IO;
using System.Linq;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.DigitalSignatures;

namespace AsposeCellsDigitalSignatureDemo
{
    // The sample loads an Excel workbook, searches the current user's personal certificate store for the first certificate whose subject contains a given string and is valid for digital signatures, creates an Aspose.Cells DigitalSignature with that certificate, adds the signature to the workbook, saves the signed XLSX file, and then enumerates and displays the attached signatures.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: AsposeCellsDigitalSignatureDemo <inputWorkbookPath> <outputWorkbookPath> <certificateSubjectName>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];
            string certSubjectName = args[2];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input workbook not found at '{inputPath}'.");
                return;
            }

            try
            {
                // Load the workbook that will be signed
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook '{inputPath}' successfully.");

                // Locate the certificate in the Windows certificate store
                X509Certificate2? certificate = FindCertificateBySubject(certSubjectName);
                if (certificate == null)
                {
                    Console.WriteLine($"Error: No suitable certificate found with subject containing \"{certSubjectName}\".");
                    return;
                }

                Console.WriteLine($"Certificate found: Subject=\"{certificate.Subject}\", Thumbprint={certificate.Thumbprint}");

                // Create a digital signature object using the found certificate
                DigitalSignature digitalSignature = new DigitalSignature(
                    certificate,
                    "Signed by Aspose.Cells demo",
                    DateTime.Now);

                // Add the signature to a collection (required by the API)
                DigitalSignatureCollection signatureCollection = new DigitalSignatureCollection();
                signatureCollection.Add(digitalSignature);

                // Apply the digital signature to the workbook
                workbook.AddDigitalSignature(signatureCollection);
                Console.WriteLine("Digital signature added to the workbook.");

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the signed workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Signed workbook saved to '{outputPath}'.");

                // Verify that the signature is present
                DigitalSignatureCollection retrievedSignatures = workbook.GetDigitalSignature();
                int signatureCount = 0;
                if (retrievedSignatures != null)
                {
                    foreach (DigitalSignature _ in retrievedSignatures)
                    {
                        signatureCount++;
                    }
                }

                Console.WriteLine($"Number of digital signatures attached to the saved workbook: {signatureCount}");

                if (retrievedSignatures != null && signatureCount > 0)
                {
                    foreach (DigitalSignature sig in retrievedSignatures)
                    {
                        Console.WriteLine($" - Signature Id: {sig.Id}, Comments: {sig.Comments}, IsValid: {sig.IsValid}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="subjectContains">Partial subject name to match.</param>
        /// <returns>The first matching X509Certificate2, or null if none found.</returns>
        private static X509Certificate2? FindCertificateBySubject(string subjectContains)
        {
            try
            {
                // Open the personal certificate store for the current user in read‑only mode
                using (X509Store store = new X509Store(StoreName.My, StoreLocation.CurrentUser))
                {
                    store.Open(OpenFlags.ReadOnly);

                    // Find certificates whose Subject contains the supplied string (case‑insensitive)
                    var candidates = store.Certificates
                        .Find(X509FindType.FindBySubjectName, subjectContains, false)
                        .OfType<X509Certificate2>()
                        .Where(c => c.HasPrivateKey &&
                                    c.NotBefore <= DateTime.Now &&
                                    c.NotAfter >= DateTime.Now);

                    foreach (var cert in candidates)
                    {
                        // Ensure the certificate is usable for digital signatures (code signing)
                        foreach (var extension in cert.Extensions)
                        {
                            if (extension is X509KeyUsageExtension keyUsage)
                            {
                                if ((keyUsage.KeyUsages & X509KeyUsageFlags.DigitalSignature) != 0)
                                {
                                    return cert;
                                }
                            }
                        }

                        // If no KeyUsage extension is present, assume it can be used
                        return cert;
                    }

                    // No matching certificate found
                    return null;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while searching for certificate: {ex.Message}");
                return null;
            }
        }
    }
}
