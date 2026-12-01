// Title: How to detect a broken VBA project signature after modifying macro code with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells check VBA project signature validity after editing macro | verify IsValidSigned becomes false when VBA code is changed in an XLSM workbook | detect broken digital signature of a signed VBA module using Aspose.Cells .NET | programmatically sign a VBA project and test signature integrity with Aspose.Cells | Aspose.Cells example for validating VBA project signature after code modification
// Tags: Aspose.Cells sign VBA project | VBA project digital signature validation | IsValidSigned property Aspose.Cells | modify VBA module after signing | XLSM workbook VBA signature integrity | self-signed certificate for VBA signing

using System;
using System.IO;
using System.Text;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.DigitalSignatures;

// The sample creates an XLSM workbook, adds a VBA class module, generates a self‑signed RSA certificate, signs the VBA project with Aspose.Cells DigitalSignature, saves and reloads to confirm the signature is valid, then edits the macro code without re‑signing, saves again, and finally shows that while the project remains marked as signed, the IsValidSigned property reports false, indicating a broken VBA digital signature.
class Program
{
    static void Main()
    {
        // Path for temporary files
        string signedPath = Path.Combine(Path.GetTempPath(), "SignedVbaProject.xlsm");
        string modifiedPath = Path.Combine(Path.GetTempPath(), "ModifiedVbaProject.xlsm");

        // 1. Create a workbook with a VBA module
        Workbook wb = new Workbook();
        VbaProject vbaProject = wb.VbaProject;

        // Add a simple module
        int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Class, "TestModule");
        VbaModule module = vbaProject.Modules[moduleIndex];
        module.Codes = "Sub HelloWorld()\r\n    MsgBox \"Hello World\"\r\nEnd Sub";

        // 2. Generate a self‑signed certificate (RSA 2048) for signing
        using (RSA rsa = RSA.Create(2048))
        {
            var certReq = new CertificateRequest(
                "CN=AsposeDemoCertificate",
                rsa,
                HashAlgorithmName.SHA256,
                RSASignaturePadding.Pkcs1);

            // Basic constraints - not a CA
            certReq.CertificateExtensions.Add(
                new X509BasicConstraintsExtension(false, false, 0, false));

            // Key usage
            certReq.CertificateExtensions.Add(
                new X509KeyUsageExtension(
                    X509KeyUsageFlags.DigitalSignature | X509KeyUsageFlags.KeyEncipherment,
                    false));

            // Subject key identifier
            certReq.CertificateExtensions.Add(
                new X509SubjectKeyIdentifierExtension(certReq.PublicKey, false));

            // Self‑sign (valid for 1 year)
            DateTimeOffset notBefore = DateTimeOffset.UtcNow.AddDays(-1);
            DateTimeOffset notAfter = notBefore.AddYears(1);
            using (X509Certificate2 cert = certReq.CreateSelfSigned(notBefore, notAfter))
            {
                // Export as PFX (include private key) with a password
                string pfxPassword = "pfxPassword123!";
                byte[] pfxBytes = cert.Export(X509ContentType.Pfx, pfxPassword);

                // 3. Create Aspose DigitalSignature from the PFX bytes
                DigitalSignature signature = new DigitalSignature(
                    pfxBytes,
                    pfxPassword,
                    "Demo VBA Project Signature",
                    DateTime.Now);

                // 4. Sign the VBA project
                vbaProject.Sign(signature);
            }
        }

        // 5. Save the signed workbook
        wb.Save(signedPath, SaveFormat.Xlsm);
        Console.WriteLine($"Signed workbook saved to: {signedPath}");

        // 6. Reload and verify signature is valid
        Workbook signedWb = new Workbook(signedPath);
        VbaProject signedVba = signedWb.VbaProject;
        Console.WriteLine($"After initial save - IsSigned: {signedVba.IsSigned}");
        Console.WriteLine($"After initial save - IsValidSigned: {signedVba.IsValidSigned}");

        // 7. Modify the VBA code without re‑signing
        VbaModule modToEdit = signedVba.Modules[0];
        string originalCode = modToEdit.Codes;
        string appendedCode = originalCode + "\r\nSub NewMacro()\r\n    MsgBox \"Added after signing\"\r\nEnd Sub";
        modToEdit.Codes = appendedCode;

        // 8. Save the modified workbook
        signedWb.Save(modifiedPath, SaveFormat.Xlsm);
        Console.WriteLine($"Modified workbook saved to: {modifiedPath}");

        // 9. Reload the modified workbook and check signature validity
        Workbook modifiedWb = new Workbook(modifiedPath);
        VbaProject modifiedVba = modifiedWb.VbaProject;
        Console.WriteLine($"After modification - IsSigned: {modifiedVba.IsSigned}");
        Console.WriteLine($"After modification - IsValidSigned: {modifiedVba.IsValidSigned}");

        // Clean up temporary files (optional)
        try
        {
            if (File.Exists(signedPath)) File.Delete(signedPath);
            if (File.Exists(modifiedPath)) File.Delete(modifiedPath);
        }
        catch
        {
            // Ignore any cleanup errors
        }
    }
}
