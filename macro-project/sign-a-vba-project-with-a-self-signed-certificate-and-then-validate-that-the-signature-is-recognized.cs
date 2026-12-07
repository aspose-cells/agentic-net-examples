// Title: Sign a VBA project in a macro‑enabled Excel workbook with a self‑signed ECDSA certificate using Aspose.Cells for .NET and verify the signature
// Common Searches: C# how to sign a VBA project in an .xlsm file with a self‑signed certificate using Aspose.Cells | Aspose.Cells verify VBA project digital signature after workbook is saved | generate self‑signed ECDSA certificate for Excel macro signing in .NET | check IsSigned and IsValidSigned properties of a VBA project with Aspose.Cells | programmatically sign and validate a VBA macro in a macro‑enabled workbook
// Tags: Aspose.Cells sign VBA project with digital certificate | self‑signed ECDSA certificate for Excel macro signing | verify VBA project signature in .xlsm using Aspose.Cells | C# generate exportable self‑signed certificate for digital signing | use IsSigned and IsValidSigned properties Aspose.Cells VBA

using System;
using System.IO;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.DigitalSignatures;

namespace AsposeCellsVbaSignatureDemo
{
    // The example creates a macro‑enabled workbook, adds a VBA module, generates a self‑signed ECDSA certificate, signs the VBA project with Aspose.Cells' DigitalSignature API, saves the file as .xlsm, reloads it, and prints the IsSigned, IsValidSigned, and overall IsDigitallySigned flags to confirm the signature is recognized.
    class Program
    {
        static void Main(string[] args)
        {
            const string signedFilePath = "SignedVbaWorkbook.xlsm";

            try
            {
                // 1. Create a new workbook (macro‑enabled) and add a worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DemoSheet";
                sheet.Cells["A1"].PutValue("VBA Signature Demo");

                // 2. Create (or get) the VBA project and add a standard module
                VbaProject vbaProject = workbook.VbaProject;
                int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Class, "DemoModule");
                VbaModule module = vbaProject.Modules[moduleIndex];
                module.Codes = @"
Sub ShowMessage()
    MsgBox ""Hello from signed VBA!""
End Sub";

                // 3. Generate a self‑signed certificate (ECDSA, SHA‑256)
                using (ECDsa ecdsa = ECDsa.Create())
                {
                    var certRequest = new CertificateRequest(
                        "cn=SelfSignedVbaCertificate",
                        ecdsa,
                        HashAlgorithmName.SHA256);

                    certRequest.CertificateExtensions.Add(
                        new X509BasicConstraintsExtension(false, false, 0, false));

                    certRequest.CertificateExtensions.Add(
                        new X509KeyUsageExtension(X509KeyUsageFlags.DigitalSignature, false));

                    certRequest.CertificateExtensions.Add(
                        new X509SubjectKeyIdentifierExtension(certRequest.PublicKey, false));

                    using (X509Certificate2 cert = certRequest.CreateSelfSigned(
                        DateTimeOffset.UtcNow.AddDays(-1),
                        DateTimeOffset.UtcNow.AddYears(1)))
                    {
                        // Make the private key exportable (required by Aspose)
                        X509Certificate2 exportableCert = new X509Certificate2(
                            cert.Export(X509ContentType.Pfx, ""),
                            "",
                            X509KeyStorageFlags.Exportable | X509KeyStorageFlags.EphemeralKeySet);

                        // 4. Create Aspose.Cells DigitalSignature object
                        DigitalSignature digitalSignature = new DigitalSignature(
                            exportableCert,
                            "Self‑signed VBA project signature",
                            DateTime.Now);

                        // 5. Sign the VBA project
                        vbaProject.Sign(digitalSignature);
                        Console.WriteLine("VBA project signed successfully.");

                        // 6. Save the workbook as a macro‑enabled file
                        workbook.Save(signedFilePath, SaveFormat.Xlsm);
                        Console.WriteLine($"Workbook saved to '{signedFilePath}'.");
                    }
                }

                // 7. Reload the workbook (ensure the file exists) and verify the signature
                if (File.Exists(signedFilePath))
                {
                    Workbook loadedWorkbook = new Workbook(signedFilePath);
                    VbaProject loadedVbaProject = loadedWorkbook.VbaProject;

                    Console.WriteLine($"IsSigned: {loadedVbaProject.IsSigned}");
                    Console.WriteLine($"IsValidSigned: {loadedVbaProject.IsValidSigned}");
                    Console.WriteLine($"Workbook.IsDigitallySigned (overall file): {loadedWorkbook.IsDigitallySigned}");
                }
                else
                {
                    Console.WriteLine($"Error: The file '{signedFilePath}' was not found.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }

            // Optional: clean up the temporary file
            // if (File.Exists(signedFilePath)) File.Delete(signedFilePath);
        }
    }
}
