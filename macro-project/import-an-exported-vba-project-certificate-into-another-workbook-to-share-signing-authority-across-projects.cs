// Title: Import a VBA project certificate from a signed .xlsm workbook and apply it to another workbook using Aspose.Cells for .NET
// Common Searches: how to copy a VBA project signing certificate from one Excel macro file to another with Aspose.Cells C# | C# Aspose.Cells import VBA certificate and sign target workbook | extract VBA project certificate from signed .xlsm using Aspose.Cells | apply existing VBA digital signature to a new macro-enabled workbook in .NET | programmatically share VBA signing authority across Excel workbooks with Aspose.Cells
// Tags: import VBA certificate Aspose.Cells | sign macro-enabled workbook C# | VBA project digital signature .NET | copy VBA signing authority between .xlsm files | Aspose.Cells VBA project certificate handling

using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.DigitalSignatures;

namespace VbaCertificateImportDemo
{
    // The example loads a signed source .xlsm file, extracts the VBA project's raw certificate data, creates an X509Certificate2 object, then loads or creates a target .xlsm workbook, ensures a VBA project exists, builds a DigitalSignature from the imported certificate, signs the target VBA project, saves the signed workbook, and verifies the signature status.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust these to point to your actual files.
            string sourceWorkbookPath = "SourceSigned.xlsm";   // Workbook that already contains a signed VBA project.
            string targetWorkbookPath = "Target.xlsm";        // Workbook that will receive the imported certificate.
            string signedTargetPath   = "TargetSigned.xlsm"; // Output workbook after signing.

            // Password for the exported certificate (if any). Empty string means no password.
            const string certificatePassword = "";

            try
            {
                // ------------------------------------------------------------
                // 1. Load the source workbook and extract its VBA certificate.
                // ------------------------------------------------------------
                if (!File.Exists(sourceWorkbookPath))
                    throw new FileNotFoundException($"Source workbook not found: {sourceWorkbookPath}");

                Workbook sourceWorkbook = new Workbook(sourceWorkbookPath);
                VbaProject sourceVbaProject = sourceWorkbook.VbaProject;

                if (!sourceVbaProject.IsSigned)
                    throw new InvalidOperationException("The source VBA project is not signed. Cannot export certificate.");

                byte[] certRawData = sourceVbaProject.CertRawData;
                if (certRawData == null || certRawData.Length == 0)
                    throw new InvalidOperationException("Certificate raw data is empty in the source workbook.");

                // Create an X509Certificate2 instance from the raw data.
                X509Certificate2 importedCertificate = new X509Certificate2(certRawData, certificatePassword);
                Console.WriteLine($"[Info] Imported certificate subject: {importedCertificate.Subject}");

                // ------------------------------------------------------------
                // 2. Load (or create) the target workbook that will receive the certificate.
                // ------------------------------------------------------------
                Workbook targetWorkbook;
                if (File.Exists(targetWorkbookPath))
                {
                    targetWorkbook = new Workbook(targetWorkbookPath);
                }
                else
                {
                    // Create a new workbook if the file does not exist.
                    targetWorkbook = new Workbook();
                    // Save as macro‑enabled to ensure a VBA project container exists.
                    targetWorkbook.Save(targetWorkbookPath, SaveFormat.Xlsm);
                    targetWorkbook = new Workbook(targetWorkbookPath);
                }

                VbaProject targetVbaProject = targetWorkbook.VbaProject;

                // Ensure the target workbook actually has a VBA project container.
                // Adding a dummy module forces the VBA project to be present.
                if (targetVbaProject.Modules.Count == 0)
                {
                    int dummyIndex = targetVbaProject.Modules.Add(VbaModuleType.Procedural, "DummyModule");
                    VbaModule dummyModule = targetVbaProject.Modules[dummyIndex];
                    dummyModule.Codes = "Sub Dummy()\nEnd Sub";
                }

                // ------------------------------------------------------------
                // 3. Create a DigitalSignature object from the imported certificate.
                // ------------------------------------------------------------
                DigitalSignature signature = new DigitalSignature(
                    importedCertificate,
                    "Imported VBA certificate from source workbook",
                    DateTime.Now);

                // ------------------------------------------------------------
                // 4. Sign the target VBA project with the imported certificate.
                // ------------------------------------------------------------
                targetVbaProject.Sign(signature);
                Console.WriteLine("[Info] Target VBA project signed successfully.");

                // ------------------------------------------------------------
                // 5. Save the signed target workbook.
                // ------------------------------------------------------------
                targetWorkbook.Save(signedTargetPath, SaveFormat.Xlsm);
                Console.WriteLine($"[Info] Signed workbook saved to: {signedTargetPath}");

                // ------------------------------------------------------------
                // 6. Verify the signature on the saved workbook.
                // ------------------------------------------------------------
                Workbook verificationWorkbook = new Workbook(signedTargetPath);
                VbaProject verificationVbaProject = verificationWorkbook.VbaProject;

                Console.WriteLine($"[Verification] IsSigned: {verificationVbaProject.IsSigned}");
                Console.WriteLine($"[Verification] IsValidSigned: {verificationVbaProject.IsValidSigned}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[Error] {ex.GetType().Name}: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
