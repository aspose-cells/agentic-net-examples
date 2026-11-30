// Title: Signing a VBA project in an XLSM workbook with a self‑signed certificate using Aspose.Cells for .NET and verifying the signature
// Common Searches: Aspose.Cells C# sign VBA project with a self‑signed certificate | How to verify VBA project signature in an XLSM file using Aspose.Cells | Create a self‑signed X509Certificate2 for signing Excel macros in .NET | Use VbaProject.IsValidSigned to confirm VBA macro signature | Programmatically add and sign a VBA module in a macro‑enabled workbook
// Tags: sign vba project Aspose.Cells | self‑signed X509Certificate2 for Excel VBA | validate vba project digital signature .NET | generate RSA certificate C# for macro signing | check VbaProject IsSigned property | macro‑enabled XLSM workbook signing

using System;
using System.IO;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.DigitalSignatures;

namespace AsposeCellsVbaSignatureDemo
{
    // The example creates a macro‑enabled XLSM workbook, adds a VBA module, generates a self‑signed RSA 2048‑bit X509Certificate2, wraps it in an Aspose.Cells DigitalSignature, signs the workbook's VbaProject, saves the file, reloads it, and demonstrates how to read the VbaProject.IsSigned, VbaProject.IsValidSigned flags and access the embedded certificate raw data.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a macro-enabled workbook (XLSM) so that a VBA project exists.
                // -----------------------------------------------------------------
                string tempPath = Path.Combine(Path.GetTempPath(), "temp_vba.xlsm");
                Workbook wb = new Workbook();
                // Save as XLSM to embed an empty VBA project.
                wb.Save(tempPath, SaveFormat.Xlsm);

                // Reload the workbook to get a VbaProject instance.
                wb = new Workbook(tempPath);
                // Clean up the temporary file.
                File.Delete(tempPath);

                // -----------------------------------------------------------------
                // 2. Add a simple VBA module.
                // -----------------------------------------------------------------
                VbaProject vbaProject = wb.VbaProject;
                if (vbaProject == null)
                {
                    Console.WriteLine("Failed to obtain VbaProject.");
                    return;
                }

                int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Class, "DemoModule");
                VbaModule module = vbaProject.Modules[moduleIndex];
                module.Codes = "Sub ShowMessage()\r\n    MsgBox \"Hello from signed VBA!\"\r\nEnd Sub";

                // -----------------------------------------------------------------
                // 3. Generate a self‑signed X509Certificate2 (RSA 2048‑bit).
                // -----------------------------------------------------------------
                using RSA rsa = RSA.Create(2048);
                var certRequest = new CertificateRequest(
                    "CN=SelfSignedVbaCertificate",
                    rsa,
                    HashAlgorithmName.SHA256,
                    RSASignaturePadding.Pkcs1);

                // Basic constraints – not a CA.
                certRequest.CertificateExtensions.Add(
                    new X509BasicConstraintsExtension(false, false, 0, false));

                // Subject Key Identifier.
                certRequest.CertificateExtensions.Add(
                    new X509SubjectKeyIdentifierExtension(certRequest.PublicKey, false));

                // Create the self‑signed certificate valid for 1 year.
                DateTimeOffset notBefore = DateTimeOffset.Now.AddDays(-1);
                DateTimeOffset notAfter = DateTimeOffset.Now.AddYears(1);
                X509Certificate2 certificate = certRequest.CreateSelfSigned(notBefore, notAfter);

                // Ensure the private key is exportable (required by Aspose).
                certificate = new X509Certificate2(
                    certificate.Export(X509ContentType.Pfx, ""),
                    "",
                    X509KeyStorageFlags.Exportable);

                // -----------------------------------------------------------------
                // 4. Create an Aspose.Cells DigitalSignature object.
                // -----------------------------------------------------------------
                DigitalSignature digitalSignature = new DigitalSignature(
                    certificate,
                    "Self‑signed VBA project signature",
                    DateTime.Now);

                // -----------------------------------------------------------------
                // 5. Sign the VBA project.
                // -----------------------------------------------------------------
                vbaProject.Sign(digitalSignature);
                Console.WriteLine("VBA project signed successfully.");

                // -----------------------------------------------------------------
                // 6. Save the signed workbook.
                // -----------------------------------------------------------------
                string signedPath = Path.Combine(Environment.CurrentDirectory, "SignedVbaWorkbook.xlsm");
                wb.Save(signedPath, SaveFormat.Xlsm);
                Console.WriteLine($"Signed workbook saved to: {signedPath}");

                // -----------------------------------------------------------------
                // 7. Reload and validate the signature.
                // -----------------------------------------------------------------
                Workbook signedWb = new Workbook(signedPath);
                VbaProject signedVba = signedWb.VbaProject;

                if (signedVba == null)
                {
                    Console.WriteLine("Reloaded workbook does not contain a VBA project.");
                }
                else
                {
                    Console.WriteLine($"IsSigned: {signedVba.IsSigned}");
                    Console.WriteLine($"IsValidSigned: {signedVba.IsValidSigned}");

                    // Additional check: raw certificate data presence.
                    if (signedVba.CertRawData != null && signedVba.CertRawData.Length > 0)
                    {
                        Console.WriteLine($"Certificate raw data length: {signedVba.CertRawData.Length} bytes");
                    }
                    else
                    {
                        Console.WriteLine("No certificate raw data found in the signed VBA project.");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
