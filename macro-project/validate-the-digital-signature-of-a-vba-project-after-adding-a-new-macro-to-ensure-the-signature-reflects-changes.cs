// Title: Validate and re‑sign a VBA project in a macro‑enabled .xlsm workbook after adding a new macro using Aspose.Cells for .NET
// Common Searches: C# verify VBA project digital signature becomes invalid after adding a macro with Aspose.Cells | Aspose.Cells re‑sign a signed .xlsm workbook after modifying VBA modules in C# | How to check IsValidSigned property of a VBA project after changes using Aspose.Cells .NET | Add a new VBA module to a signed workbook and update its digital signature with Aspose.Cells | Load a PFX certificate and sign a VBA project in a macro‑enabled Excel file using Aspose.Cells C#
// Tags: Aspose.Cells VBA digital signature validation | C# re‑sign signed .xlsm workbook | Aspose.Cells IsValidSigned check after VBA changes | add VBA module and re‑sign with Aspose.Cells | load PFX certificate for Excel VBA signing in .NET

using System;
using System.IO;
using System.Text;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.DigitalSignatures;

namespace AsposeCellsVbaSignatureDemo
{
    // The example loads a PFX certificate, creates or opens a macro‑enabled .xlsm workbook, ensures a VBA project exists, signs it with Aspose.Cells DigitalSignature, and verifies the signature via IsSigned and IsValidSigned. After signing, a new VBA module is added without re‑signing, demonstrating that the signature becomes invalid. The workbook is then re‑signed, validated again, and saved, showing how to maintain a correct digital signature after VBA changes.
    class Program
    {
        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // Expected arguments:
            //   args[0] - Path to a PFX certificate file (must contain a private key)
            //   args[1] - Password for the PFX file
            //   args[2] - (Optional) Path to an existing signed .xlsm workbook.
            // ------------------------------------------------------------
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: Program.exe <certificate.pfx> <certPassword> [signedWorkbook.xlsm]");
                return;
            }

            string certPath = args[0];
            string certPassword = args[1];
            string existingWorkbookPath = args.Length >= 3 ? args[2] : null;

            if (!File.Exists(certPath))
            {
                Console.WriteLine($"Certificate file not found: {certPath}");
                return;
            }

            // Load the certificate (must contain a private key for signing)
            X509Certificate2 certificate;
            try
            {
                certificate = new X509Certificate2(certPath, certPassword);
                if (!certificate.HasPrivateKey)
                {
                    Console.WriteLine("The provided certificate does not contain a private key required for signing.");
                    return;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load certificate: {ex.Message}");
                return;
            }

            // ------------------------------------------------------------
            // Step 1: Create or load a workbook that contains a VBA project.
            // ------------------------------------------------------------
            Workbook workbook;
            if (!string.IsNullOrEmpty(existingWorkbookPath) && File.Exists(existingWorkbookPath))
            {
                try
                {
                    workbook = new Workbook(existingWorkbookPath);
                    Console.WriteLine($"Loaded workbook from '{existingWorkbookPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }
            }
            else
            {
                // Create a new workbook (macro‑enabled)
                workbook = new Workbook();
                Console.WriteLine("Created a new workbook.");
            }

            // Ensure the workbook is saved as a macro‑enabled format later
            // ------------------------------------------------------------
            // Step 2: Add an initial VBA module (if none exists) and sign the project.
            // ------------------------------------------------------------
            VbaProject vbaProject = workbook.VbaProject;
            if (vbaProject == null)
            {
                Console.WriteLine("Workbook does not contain a VBA project. Saving as .xlsm to create one.");
                // Save as .xlsm and reload to get a VBA project instance
                using (MemoryStream tempStream = new MemoryStream())
                {
                    workbook.Save(tempStream, SaveFormat.Xlsm);
                    tempStream.Position = 0;
                    workbook = new Workbook(tempStream);
                    vbaProject = workbook.VbaProject;
                }
            }

            // Add an initial module only if there are no modules yet
            if (vbaProject.Modules.Count == 0)
            {
                int initIdx = vbaProject.Modules.Add(VbaModuleType.Class, "InitialModule");
                VbaModule initModule = vbaProject.Modules[initIdx];
                initModule.Codes = "Sub InitialMacro()\r\n    MsgBox \"Initial macro\"\r\nEnd Sub";
                Console.WriteLine("Added initial VBA module 'InitialModule'.");
            }

            // Sign the VBA project
            DigitalSignature signature = new DigitalSignature(certificate, "Initial signing of VBA project", DateTime.UtcNow);
            try
            {
                vbaProject.Sign(signature);
                Console.WriteLine("VBA project signed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error signing VBA project: {ex.Message}");
                return;
            }

            // Save the signed workbook to a memory stream for later verification
            MemoryStream signedStream = new MemoryStream();
            workbook.Save(signedStream, SaveFormat.Xlsm);
            signedStream.Position = 0;

            // ------------------------------------------------------------
            // Step 3: Verify that the signature is present and valid.
            // ------------------------------------------------------------
            Workbook verifyWorkbook = new Workbook(signedStream);
            VbaProject verifyProject = verifyWorkbook.VbaProject;

            Console.WriteLine($"After initial signing -> IsSigned: {verifyProject.IsSigned}, IsValidSigned: {verifyProject.IsValidSigned}");

            // ------------------------------------------------------------
            // Step 4: Add a new macro after the project has been signed.
            // ------------------------------------------------------------
            int newIdx = verifyProject.Modules.Add(VbaModuleType.Class, "NewMacroModule");
            VbaModule newModule = verifyProject.Modules[newIdx];
            newModule.Codes = "Sub NewMacro()\r\n    MsgBox \"New macro added after signing\"\r\nEnd Sub";
            Console.WriteLine("Added new VBA module 'NewMacroModule' after signing.");

            // Save the workbook with the added macro (but without re‑signing)
            MemoryStream afterChangeStream = new MemoryStream();
            verifyWorkbook.Save(afterChangeStream, SaveFormat.Xlsm);
            afterChangeStream.Position = 0;

            // ------------------------------------------------------------
            // Step 5: Validate that the signature is now invalid because the content changed.
            // ------------------------------------------------------------
            Workbook afterChangeWorkbook = new Workbook(afterChangeStream);
            VbaProject afterChangeProject = afterChangeWorkbook.VbaProject;

            Console.WriteLine($"After adding new macro -> IsSigned: {afterChangeProject.IsSigned}, IsValidSigned: {afterChangeProject.IsValidSigned}");

            // ------------------------------------------------------------
            // Step 6: Re‑sign the VBA project to reflect the new changes.
            // ------------------------------------------------------------
            DigitalSignature reSignature = new DigitalSignature(certificate, "Re‑sign after adding new macro", DateTime.UtcNow);
            try
            {
                afterChangeProject.Sign(reSignature);
                Console.WriteLine("VBA project re‑signed successfully after adding new macro.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error re‑signing VBA project: {ex.Message}");
                return;
            }

            // Save the re‑signed workbook
            MemoryStream finalStream = new MemoryStream();
            afterChangeWorkbook.Save(finalStream, SaveFormat.Xlsm);
            finalStream.Position = 0;

            // ------------------------------------------------------------
            // Step 7: Final verification – signature should be valid now.
            // ------------------------------------------------------------
            Workbook finalWorkbook = new Workbook(finalStream);
            VbaProject finalProject = finalWorkbook.VbaProject;

            Console.WriteLine($"After re‑signing -> IsSigned: {finalProject.IsSigned}, IsValidSigned: {finalProject.IsValidSigned}");

            // ------------------------------------------------------------
            // Optional: write the final workbook to disk for manual inspection.
            // ------------------------------------------------------------
            string outputPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Desktop), "VbaSignatureDemo_Final.xlsm");
            try
            {
                finalWorkbook.Save(outputPath, SaveFormat.Xlsm);
                Console.WriteLine($"Final workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save final workbook: {ex.Message}");
            }

            // Clean up streams
            signedStream.Dispose();
            afterChangeStream.Dispose();
            finalStream.Dispose();

            Console.WriteLine("Demo completed.");
        }
    }
}
