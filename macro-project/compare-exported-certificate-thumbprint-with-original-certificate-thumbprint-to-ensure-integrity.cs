// Title: Verify a signed macro-enabled Excel workbook by comparing its VBA project thumbprint with the original .pfx certificate using Aspose.Cells for .NET (C#)
// Common Searches: C# code to extract VBA project certificate thumbprint from a signed .xlsm using Aspose.Cells | compare extracted thumbprint with original .pfx certificate in Aspose.Cells .NET | verify integrity of signed macro-enabled workbook by checking VBA project thumbprint | Aspose.Cells get VBA project IsSigned and IsValidSigned flags in C# | normalize X509Certificate2 thumbprint for comparison in .NET
// Tags: extract VBA project thumbprint Aspose.Cells | compare workbook thumbprint with original certificate | verify signed macro workbook integrity C# | normalize X509Certificate2 thumbprint .NET | access VBA project signing information Aspose.Cells

using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace CertificateThumbprintComparer
{
    // The example loads a macro-enabled Excel workbook with Aspose.Cells, accesses its VBA project, extracts the embedded certificate raw data, creates an X509Certificate2 object to obtain and normalize the workbook's thumbprint, loads the original .pfx certificate (using the provided password), normalizes its thumbprint, and then compares the two values. It outputs a success or failure message and displays the VBA project's IsSigned and IsValidSigned properties.
    class Program
    {
        static void Main(string[] args)
        {
            // Expected arguments:
            // 1. Path to the macro-enabled workbook (e.g., SignedWorkbook.xlsm)
            // 2. Path to the original certificate file (e.g., Cert.pfx)
            // 3. Password for the original certificate (empty string if none)

            if (args.Length < 2)
            {
                Console.WriteLine("Usage: CertificateThumbprintComparer <WorkbookPath> <CertificatePath> [CertificatePassword]");
                return;
            }

            string workbookPath = args[0];
            string certificatePath = args[1];
            string certificatePassword = args.Length >= 3 ? args[2] : string.Empty;

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                return;
            }

            if (!File.Exists(certificatePath))
            {
                Console.WriteLine($"Error: Certificate file not found at '{certificatePath}'.");
                return;
            }

            try
            {
                // Load the workbook (must be macro-enabled to contain a VBA project)
                Workbook workbook = new Workbook(workbookPath);

                // Access the VBA project
                VbaProject vbaProject = workbook.VbaProject;

                if (vbaProject == null)
                {
                    Console.WriteLine("The workbook does not contain a VBA project.");
                    return;
                }

                // Check if the VBA project is signed
                if (!vbaProject.IsSigned)
                {
                    Console.WriteLine("The VBA project is not signed. No certificate data available.");
                    return;
                }

                // Retrieve the raw certificate data from the VBA project
                byte[] certRawData = vbaProject.CertRawData;

                if (certRawData == null || certRawData.Length == 0)
                {
                    Console.WriteLine("Certificate raw data is empty. Cannot compute thumbprint.");
                    return;
                }

                // Create an X509Certificate2 instance from the raw data extracted from the workbook
                X509Certificate2 workbookCertificate = new X509Certificate2(certRawData);
                string workbookThumbprint = NormalizeThumbprint(workbookCertificate.Thumbprint);
                Console.WriteLine($"Thumbprint extracted from workbook's VBA project: {workbookThumbprint}");

                // Load the original certificate (the one that should have been used to sign)
                X509Certificate2 originalCertificate = new X509Certificate2(certificatePath, certificatePassword);
                string originalThumbprint = NormalizeThumbprint(originalCertificate.Thumbprint);
                Console.WriteLine($"Thumbprint of the original certificate file: {originalThumbprint}");

                // Compare the thumbprints
                if (string.Equals(workbookThumbprint, originalThumbprint, StringComparison.OrdinalIgnoreCase))
                {
                    Console.WriteLine("SUCCESS: The thumbprints match. Integrity verified.");
                }
                else
                {
                    Console.WriteLine("FAILURE: The thumbprints do NOT match. Integrity compromised.");
                }

                // Optional: Verify the signature validity reported by Aspose.Cells
                Console.WriteLine($"VBA Project IsSigned: {vbaProject.IsSigned}");
                Console.WriteLine($"VBA Project IsValidSigned: {vbaProject.IsValidSigned}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static string NormalizeThumbprint(string thumbprint)
        {
            if (thumbprint == null) return string.Empty;
            return thumbprint.Replace(" ", string.Empty).ToUpperInvariant();
        }
    }
}
