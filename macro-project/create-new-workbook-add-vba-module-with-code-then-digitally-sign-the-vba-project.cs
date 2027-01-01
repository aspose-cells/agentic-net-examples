// Title: Generate a macro‑enabled .xlsm workbook, insert a procedural VBA module, and digitally sign the VBA project with a self‑signed certificate using Aspose.Cells for .NET (C#)
// Common Searches: how to programmatically add a VBA module to an .xlsm workbook and sign it using Aspose.Cells in C# | C# create self‑signed X509Certificate2 for code signing and apply it to a VBA project with Aspose.Cells | verify VBA project digital signature after saving a macro‑enabled Excel file using Aspose.Cells .NET | example of signing VBA macros in a workbook with Aspose.Cells API | check IsSigned and IsValidSigned properties of a VBA project after signing with Aspose.Cells
// Tags: create macro-enabled workbook Aspose.Cells C# | add procedural VBA module Aspose.Cells API | sign VBA project DigitalSignature Aspose.Cells | self-signed X509Certificate2 code signing .NET | verify VBA project signature Aspose.Cells

using System;
using System.IO;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.DigitalSignatures;

namespace AsposeCellsVbaSigningDemo
{
    // Demonstrates creating a new workbook, adding a standard VBA module, generating an in‑memory self‑signed code‑signing certificate, applying a DigitalSignature to the VBA project, saving as an .xlsm file, and confirming the signature status on reload using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and add a VBA module with some code.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();

                // Ensure the workbook will be saved as a macro‑enabled file.
                // The VbaProject property is always available (it may be empty).
                VbaProject vbaProject = workbook.VbaProject;

                // Add a new standard module (Procedural) named "DemoModule".
                int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Procedural, "DemoModule");
                VbaModule vbaModule = vbaProject.Modules[moduleIndex];

                // Set VBA source code for the module.
                vbaModule.Codes =
@"Sub ShowMessage()
    MsgBox ""Hello from VBA!""
End Sub";

                // -----------------------------------------------------------------
                // 2. Create a self‑signed X509Certificate2 in memory.
                // -----------------------------------------------------------------
                const string certPassword = "p@ssw0rd";

                using (RSA rsa = RSA.Create(2048))
                {
                    var request = new CertificateRequest(
                        "cn=AsposeCellsVbaSigningDemo",
                        rsa,
                        HashAlgorithmName.SHA256,
                        RSASignaturePadding.Pkcs1);

                    // Basic constraints - not a CA.
                    request.CertificateExtensions.Add(
                        new X509BasicConstraintsExtension(false, false, 0, false));

                    // Key usage - digital signature.
                    request.CertificateExtensions.Add(
                        new X509KeyUsageExtension(
                            X509KeyUsageFlags.DigitalSignature, false));

                    // Enhanced key usage - code signing.
                    request.CertificateExtensions.Add(
                        new X509EnhancedKeyUsageExtension(
                            new OidCollection { new Oid("1.3.6.1.5.5.7.3.3") }, false));

                    // Create the self‑signed certificate (valid for 1 year).
                    using (X509Certificate2 cert = request.CreateSelfSigned(
                        DateTimeOffset.UtcNow.AddDays(-1),
                        DateTimeOffset.UtcNow.AddYears(1)))
                    {
                        // Export to a PFX byte array so we can re‑import with a password.
                        byte[] pfxBytes = cert.Export(X509ContentType.Pfx, certPassword);
                        X509Certificate2 certWithKey = new X509Certificate2(
                            pfxBytes,
                            certPassword,
                            X509KeyStorageFlags.Exportable | X509KeyStorageFlags.PersistKeySet);

                        // -----------------------------------------------------------------
                        // 3. Create a DigitalSignature object and sign the VBA project.
                        // -----------------------------------------------------------------
                        DigitalSignature digitalSignature = new DigitalSignature(
                            certWithKey,
                            "Signed by Aspose.Cells demo",
                            DateTime.Now);

                        // Sign the VBA project.
                        vbaProject.Sign(digitalSignature);

                        // -----------------------------------------------------------------
                        // 4. Save the workbook as a macro‑enabled file.
                        // -----------------------------------------------------------------
                        string outputPath = Path.Combine(
                            Environment.GetFolderPath(Environment.SpecialFolder.Desktop),
                            "SignedVbaWorkbook.xlsm");

                        workbook.Save(outputPath, SaveFormat.Xlsm);
                        Console.WriteLine($"Workbook saved to: {outputPath}");

                        // -----------------------------------------------------------------
                        // 5. Load the saved workbook and verify the signature.
                        // -----------------------------------------------------------------
                        Workbook loadedWorkbook = new Workbook(outputPath);
                        VbaProject loadedVbaProject = loadedWorkbook.VbaProject;

                        Console.WriteLine($"VBA Project IsSigned: {loadedVbaProject.IsSigned}");
                        Console.WriteLine($"VBA Project IsValidSigned: {loadedVbaProject.IsValidSigned}");

                        // Optionally, display the raw certificate data length.
                        if (loadedVbaProject.IsSigned)
                        {
                            byte[] certRaw = loadedVbaProject.CertRawData;
                            Console.WriteLine($"Certificate raw data length: {certRaw?.Length ?? 0}");
                        }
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
