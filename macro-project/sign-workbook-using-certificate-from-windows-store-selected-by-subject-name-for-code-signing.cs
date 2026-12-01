// Title: Digitally sign an .xlsx or .xlsm workbook using a Windows certificate selected by subject name with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells add digital signature to an Excel workbook using a certificate from the CurrentUser store by subject | How to locate an X509Certificate2 by partial subject name and sign a .xlsx file with Aspose.Cells | Apply a Windows code‑signing certificate to a macro‑enabled .xlsm workbook using Aspose.Cells API | Aspose.Cells workbook.AddDigitalSignature example with certificate retrieved from Windows store | Sign Excel files with a Windows certificate in .NET without exporting the certificate to a file
// Tags: Aspose.Cells digital signature API | sign xlsx workbook with X509Certificate2 | retrieve certificate from CurrentUser My store by subject | C# add digital signature to Excel file using Aspose.Cells | code signing certificate Windows store Excel

using System;
using System.IO;
using System.Linq;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.DigitalSignatures;

namespace AsposeCellsDigitalSignatureDemo
{
    // The sample loads an OOXML workbook (.xlsx or .xlsm), searches the CurrentUser Personal certificate store for the first X509Certificate2 whose subject contains a specified string and has a private key, creates a DigitalSignature with that certificate, adds it to the workbook via Aspose.Cells' AddDigitalSignature method, and saves the signed workbook to the designated output path.
    class Program
    {
        /// <param name="args">
        /// args[0] - Path to the input workbook (must be an OOXML format such as .xlsx or .xlsm).<br/>
        /// args[1] - Path where the signed workbook will be saved.<br/>
        /// args[2] - Subject name (or part of it) of the certificate to use for signing.
        /// </param>
        static void Main(string[] args)
        {
            if (args.Length < 3)
            {
                Console.WriteLine("Usage: AsposeCellsDigitalSignatureDemo <inputWorkbook> <outputWorkbook> <certificateSubject>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];
            string certSubjectSearch = args[2];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file '{inputPath}' does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook '{inputPath}' successfully.");

                // Locate the certificate in the CurrentUser's Personal store
                X509Certificate2 signingCertificate = FindCertificateBySubject(certSubjectSearch);
                if (signingCertificate == null)
                {
                    Console.WriteLine($"Error: No certificate with subject containing \"{certSubjectSearch}\" and a private key was found in the CurrentUser\\My store.");
                    return;
                }

                Console.WriteLine($"Certificate found: Subject=\"{signingCertificate.Subject}\", Thumbprint={signingCertificate.Thumbprint}");

                // Create a digital signature object
                DigitalSignature digitalSignature = new DigitalSignature(
                    signingCertificate,
                    "Signed by Aspose.Cells demo",
                    DateTime.UtcNow);

                // Add the signature to a collection (required by the API)
                DigitalSignatureCollection signatureCollection = new DigitalSignatureCollection();
                signatureCollection.Add(digitalSignature);

                // Apply the digital signature to the workbook
                workbook.AddDigitalSignature(signatureCollection);
                Console.WriteLine("Digital signature added to the workbook.");

                // Save the signed workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Signed workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Searches the CurrentUser\My (Personal) certificate store for a certificate whose
        /// subject contains the specified text (case‑insensitive) and that has an associated private key.
        /// </summary>
        /// <param name="subjectPart">Partial subject name to search for.</param>
        /// <returns>The first matching X509Certificate2, or null if none found.</returns>
        private static X509Certificate2 FindCertificateBySubject(string subjectPart)
        {
            if (string.IsNullOrWhiteSpace(subjectPart))
                return null;

            X509Store store = new X509Store(StoreName.My, StoreLocation.CurrentUser);
            try
            {
                store.Open(OpenFlags.ReadOnly);
                // Use LINQ to find the first certificate that matches the criteria
                var cert = store.Certificates
                    .Cast<X509Certificate2>()
                    .FirstOrDefault(c =>
                        c.HasPrivateKey &&
                        c.Subject.IndexOf(subjectPart, StringComparison.OrdinalIgnoreCase) >= 0);
                return cert;
            }
            finally
            {
                store.Close();
            }
        }
    }
}
