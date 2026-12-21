// Title: Check VbaProject.IsSigned after digitally signing a macro‑enabled Excel workbook with Aspose.Cells in C#
// Common Searches: C# Aspose.Cells add digital signature to VBA project and read IsSigned | How to check if a VBA project is signed after saving an .xlsm file with Aspose.Cells | Verify VBA project signature status using Aspose.Cells API in C# | Read VbaProject.IsValidSigned after programmatically signing a macro workbook | Programmatically sign an Excel macro‑enabled workbook and confirm signature with Aspose.Cells
// Tags: Aspose.Cells VBA project digital signing C# | VbaProject IsSigned verification | sign .xlsm workbook programmatically | self‑signed X509 certificate for Excel macro | validate VBA project signature status

using System;
using System.IO;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.DigitalSignatures;

namespace AsposeCellsVbaSignatureDemo
{
    // The example creates a macro‑enabled workbook, adds a VBA class module, generates a self‑signed X509 certificate, builds a DigitalSignature object, signs the VbaProject, prints the IsSigned and IsValidSigned flags before and after saving, reloads the saved file, and verifies the signature status again.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for temporary files
            string tempDir = Path.Combine(Path.GetTempPath(), "AsposeVbaSignatureDemo");
            Directory.CreateDirectory(tempDir);
            string unsignedPath = Path.Combine(tempDir, "UnsignedWorkbook.xlsm");
            string signedPath = Path.Combine(tempDir, "SignedWorkbook.xlsm");

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and save it as a macro‑enabled file
                // ------------------------------------------------------------
                Workbook wb = new Workbook();
                wb.Save(unsignedPath, SaveFormat.Xlsm);

                // Reload the workbook so that the VBA project is initialized
                if (!File.Exists(unsignedPath))
                {
                    Console.WriteLine("Unsigned workbook not found.");
                    return;
                }

                wb = new Workbook(unsignedPath);
                VbaProject vbaProject = wb.VbaProject;
                if (vbaProject == null)
                {
                    Console.WriteLine("Failed to obtain VBA project.");
                    return;
                }

                // ------------------------------------------------------------
                // 2. Add a VBA module with simple code
                // ------------------------------------------------------------
                // Use Class type (Standard type is not available in this version)
                int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Class, "DemoModule");
                VbaModule module = vbaProject.Modules[moduleIndex];
                module.Codes = @"Sub ShowMessage()
    MsgBox ""Hello from Aspose.Cells VBA!""
End Sub";

                // ------------------------------------------------------------
                // 3. Create a self‑signed certificate (no external files required)
                // ------------------------------------------------------------
                using (RSA rsa = RSA.Create(2048))
                {
                    var certRequest = new CertificateRequest(
                        "cn=AsposeDemoCertificate",
                        rsa,
                        HashAlgorithmName.SHA256,
                        RSASignaturePadding.Pkcs1);

                    // Basic constraints - not a CA
                    certRequest.CertificateExtensions.Add(
                        new X509BasicConstraintsExtension(false, false, 0, false));

                    // Key usage - digital signature
                    certRequest.CertificateExtensions.Add(
                        new X509KeyUsageExtension(X509KeyUsageFlags.DigitalSignature, false));

                    // Create a self‑signed certificate valid for 1 year
                    using (X509Certificate2 cert = certRequest.CreateSelfSigned(
                        DateTimeOffset.Now.AddDays(-1),
                        DateTimeOffset.Now.AddYears(1)))
                    {
                        // ------------------------------------------------------------
                        // 4. Build a DigitalSignature object from the certificate
                        // ------------------------------------------------------------
                        DigitalSignature digitalSignature = new DigitalSignature(
                            cert,
                            "Signed by Aspose.Cells demo",
                            DateTime.Now);

                        // ------------------------------------------------------------
                        // 5. Sign the VBA project
                        // ------------------------------------------------------------
                        vbaProject.Sign(digitalSignature);

                        // ------------------------------------------------------------
                        // 6. Verify the signature status before saving
                        // ------------------------------------------------------------
                        Console.WriteLine("After signing (in‑memory):");
                        Console.WriteLine($"  IsSigned      = {vbaProject.IsSigned}");
                        Console.WriteLine($"  IsValidSigned = {vbaProject.IsValidSigned}");

                        // ------------------------------------------------------------
                        // 7. Save the signed workbook
                        // ------------------------------------------------------------
                        wb.Save(signedPath, SaveFormat.Xlsm);
                    }
                }

                // ------------------------------------------------------------
                // 8. Reload the saved workbook and check the signature again
                // ------------------------------------------------------------
                if (File.Exists(signedPath))
                {
                    Workbook signedWb = new Workbook(signedPath);
                    VbaProject signedVba = signedWb.VbaProject;

                    Console.WriteLine("\nAfter reloading the saved file:");
                    Console.WriteLine($"  IsSigned      = {signedVba.IsSigned}");
                    Console.WriteLine($"  IsValidSigned = {signedVba.IsValidSigned}");
                }
                else
                {
                    Console.WriteLine("Signed workbook not found.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
            finally
            {
                // Clean up temporary files (optional)
                try
                {
                    if (File.Exists(unsignedPath)) File.Delete(unsignedPath);
                    if (File.Exists(signedPath)) File.Delete(signedPath);
                    if (Directory.Exists(tempDir)) Directory.Delete(tempDir, true);
                }
                catch
                {
                    // Ignored – cleanup is best‑effort
                }
            }
        }
    }
}
