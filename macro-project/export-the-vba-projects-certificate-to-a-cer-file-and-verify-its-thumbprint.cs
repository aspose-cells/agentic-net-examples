// Title: Export a VBA project's signing certificate to a .cer file and validate its SHA‑1 thumbprint with Aspose.Cells for .NET (C#)
// Common Searches: how to extract a signed VBA project's certificate to a .cer file using Aspose.Cells in C# | C# code to verify the thumbprint of a VBA macro certificate from an .xlsm workbook | Aspose.Cells export VBA certificate and compare SHA1 thumbprint with X509Certificate2 | retrieve CertRawData from VbaProject and save as .cer using Aspose.Cells | compute and compare VBA project certificate thumbprint in .NET
// Tags: Aspose.Cells export VBA signing certificate | C# save VBA CertRawData as .cer | X509Certificate2 thumbprint verification | SHA1 hash comparison for VBA certificate | load signed VBA project workbook

using System;
using System.IO;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsVbaCertificateExport
{
    // The example loads a signed .xlsm workbook, accesses its VbaProject, extracts the CertRawData, writes it to a .cer file, loads the certificate with X509Certificate2, displays the built‑in thumbprint, manually computes the SHA‑1 hash of the raw data, and confirms that both thumbprints match.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook that contains a signed VBA project.
            // Adjust this path to point to an existing .xlsm file with a signed VBA project.
            const string workbookPath = "SignedWorkbook.xlsm";

            // Path where the extracted certificate will be saved.
            const string exportedCertPath = "VbaCertificate.cer";

            try
            {
                if (!File.Exists(workbookPath))
                {
                    Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);

                // Access the VBA project.
                VbaProject vbaProject = workbook.VbaProject;

                // Verify that the VBA project is signed.
                if (!vbaProject.IsSigned)
                {
                    Console.WriteLine("The VBA project in the workbook is not signed. No certificate to export.");
                    return;
                }

                // Retrieve the raw certificate data.
                byte[] certRawData = vbaProject.CertRawData;

                if (certRawData == null || certRawData.Length == 0)
                {
                    Console.WriteLine("Certificate raw data is empty. Cannot export.");
                    return;
                }

                // Export the certificate to a .cer file.
                File.WriteAllBytes(exportedCertPath, certRawData);
                Console.WriteLine($"Certificate exported successfully to '{exportedCertPath}'.");

                // Load the certificate from the raw bytes.
                X509Certificate2 certificate = new X509Certificate2(certRawData);

                // Get the thumbprint reported by the X509Certificate2 class (SHA‑1 hash, uppercase, no spaces).
                string thumbprintFromCert = certificate.Thumbprint;
                Console.WriteLine($"Thumbprint (from X509Certificate2): {thumbprintFromCert}");

                // Compute the SHA‑1 hash manually to verify the thumbprint.
                using (SHA1 sha1 = SHA1.Create())
                {
                    byte[] hashBytes = sha1.ComputeHash(certRawData);
                    string computedThumbprint = BitConverter.ToString(hashBytes).Replace("-", string.Empty);
                    Console.WriteLine($"Thumbprint (computed manually): {computedThumbprint}");

                    bool thumbsMatch = string.Equals(
                        thumbprintFromCert,
                        computedThumbprint,
                        StringComparison.OrdinalIgnoreCase);

                    Console.WriteLine($"Thumbprint verification result: {(thumbsMatch ? "MATCH" : "MISMATCH")}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
