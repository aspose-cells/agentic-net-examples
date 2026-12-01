// Title: Digitally sign a VBA project in an XLSM workbook using a certificate thumbprint from the Windows certificate store with Aspose.Cells for .NET
// Common Searches: C# how to sign a macro-enabled Excel workbook VBA project using a certificate thumbprint with Aspose.Cells | Aspose.Cells example for signing a VBA project from the Windows certificate store | Find X509Certificate2 by thumbprint and apply a digital signature to a VBA project in .NET | Programmatically verify VBA project signature after signing with Aspose.Cells | Create and sign a VBA project in an XLSM file using Aspose.Cells and a user‑store certificate
// Tags: Aspose.Cells VBA digital signature | X509 certificate thumbprint lookup in CurrentUser store | C# sign XLSM VBA project | validate VBA project signature with Aspose.Cells | ensure VBA project exists before signing

using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.DigitalSignatures;

namespace AsposeCellsVbaSign
{
    // The example loads a macro‑enabled XLSM workbook, creates a VBA project if missing, locates an X509Certificate2 in the CurrentUser "My" store using a supplied thumbprint, builds a DigitalSignature, signs the VBA project via Aspose.Cells, saves the signed workbook, and then checks the signature and its validity.
    class Program
    {
        static void Main(string[] args)
        {
            // Expected arguments:
            // 0 - Path to the input macro-enabled workbook (XLSM)
            // 1 - Path where the signed workbook will be saved
            // 2 - Thumbprint of the certificate stored in the Windows certificate store
            if (args.Length < 3)
            {
                Console.WriteLine("Usage: Program.exe <input.xlsm> <output.xlsm> <certificateThumbprint>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];
            string thumbprint = args[2];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook (must be a macro-enabled file)
                Workbook workbook = new Workbook(inputPath);

                // Ensure the workbook actually contains a VBA project.
                // If not, create one by saving as XLSM and reloading.
                if (workbook.VbaProject == null)
                {
                    Console.WriteLine("Workbook does not contain a VBA project. Creating a new VBA project...");
                    string tempPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString() + ".xlsm");
                    workbook.Save(tempPath, SaveFormat.Xlsm);
                    workbook = new Workbook(tempPath);
                    File.Delete(tempPath);
                }

                // Locate the certificate in the CurrentUser "My" store using the thumbprint.
                X509Certificate2 certificate = FindCertificateByThumbprint(thumbprint);
                if (certificate == null)
                {
                    Console.WriteLine($"Error: Certificate with thumbprint \"{thumbprint}\" not found in the CurrentUser store.");
                    return;
                }

                // Create a DigitalSignature object using the found certificate.
                DigitalSignature digitalSignature = new DigitalSignature(
                    certificate,
                    "Signed VBA project using Aspose.Cells",
                    DateTime.Now);

                // Sign the VBA project.
                workbook.VbaProject.Sign(digitalSignature);
                Console.WriteLine("VBA project successfully signed.");

                // Save the signed workbook.
                workbook.Save(outputPath, SaveFormat.Xlsm);
                Console.WriteLine($"Signed workbook saved to \"{outputPath}\".");

                // Verify the signature after saving.
                Workbook verificationWorkbook = new Workbook(outputPath);
                Console.WriteLine($"Is VBA project signed? {verificationWorkbook.VbaProject.IsSigned}");
                Console.WriteLine($"Is the signature valid? {verificationWorkbook.VbaProject.IsValidSigned}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="thumbprint">The thumbprint of the certificate (case‑insensitive, spaces ignored).</param>
        /// <returns>The matching X509Certificate2 if found; otherwise null.</returns>
        private static X509Certificate2 FindCertificateByThumbprint(string thumbprint)
        {
            if (string.IsNullOrWhiteSpace(thumbprint))
                return null;

            // Normalise thumbprint: remove spaces and convert to upper case.
            string normalizedTarget = thumbprint.Replace(" ", string.Empty).ToUpperInvariant();

            X509Store store = new X509Store(StoreName.My, StoreLocation.CurrentUser);
            try
            {
                store.Open(OpenFlags.ReadOnly);
                foreach (X509Certificate2 cert in store.Certificates)
                {
                    if (cert?.Thumbprint == null)
                        continue;

                    string normalizedCertThumb = cert.Thumbprint.Replace(" ", string.Empty).ToUpperInvariant();
                    if (normalizedCertThumb == normalizedTarget)
                    {
                        return cert;
                    }
                }
            }
            finally
            {
                store.Close();
            }

            return null;
        }
    }
}
