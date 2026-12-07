// Title: Re‑sign a VBA project in an XLSM workbook after modifying code using Aspose.Cells for .NET (C#)
// Common Searches: how to re‑sign a VBA project in an XLSM file with Aspose.Cells C# | add a new VBA module and sign it programmatically using Aspose.Cells for .NET | verify VBA project digital signature after code changes with Aspose.Cells | C# example for signing a VBA project using a PFX certificate in Aspose.Cells | Aspose.Cells re‑sign macro‑enabled workbook after editing VBA code
// Tags: Aspose.Cells VBA project digital signing | C# insert VBA module Aspose.Cells | XLSM workbook signature X509Certificate2 | validate VBA signature Aspose.Cells | re‑sign macro‑enabled Excel file C#

using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.DigitalSignatures;

namespace VbaReSignDemo
{
    // The sample loads a macro‑enabled XLSM workbook, ensures a VBA project exists, adds a procedural module with sample code, creates a DigitalSignature from a PFX certificate, signs the VBA project, saves the workbook, and then reloads it to confirm that the VBA project is signed and the signature is valid.
    class Program
    {
        static void Main(string[] args)
        {
            // Expected arguments:
            // 0 - Path to the source macro‑enabled workbook (xlsm) that is already signed
            // 1 - Path where the re‑signed workbook will be saved
            // 2 - Path to the signing certificate (PFX file)
            // 3 - Password for the certificate
            // 4 - Optional comment for the digital signature
            if (args.Length < 4)
            {
                Console.WriteLine("Usage: VbaReSignDemo <source.xlsm> <output.xlsm> <certificate.pfx> <certPassword> [signatureComment]");
                return;
            }

            string sourcePath = args[0];
            string outputPath = args[1];
            string certPath = args[2];
            string certPassword = args[3];
            string signatureComment = args.Length >= 5 ? args[4] : "Re‑signed VBA project";

            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: Source workbook not found at '{sourcePath}'.");
                return;
            }

            if (!File.Exists(certPath))
            {
                Console.WriteLine($"Error: Certificate file not found at '{certPath}'.");
                return;
            }

            try
            {
                // Load the workbook that contains a VBA project
                Workbook workbook = new Workbook(sourcePath);
                VbaProject vbaProject = workbook.VbaProject;

                if (vbaProject == null)
                {
                    Console.WriteLine("The workbook does not contain a VBA project. Creating a new macro‑enabled workbook.");
                    // Save as macro‑enabled to force creation of a VBA project, then reload
                    string tempPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString() + ".xlsm");
                    workbook.Save(tempPath, SaveFormat.Xlsm);
                    workbook = new Workbook(tempPath);
                    vbaProject = workbook.VbaProject;
                    File.Delete(tempPath);
                }

                // -------------------------------------------------
                // 1. Modify VBA code (example: add a new standard module)
                // -------------------------------------------------
                const string newModuleName = "ReSignedHelper";
                int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Procedural, newModuleName);
                VbaModule newModule = vbaProject.Modules[moduleIndex];
                newModule.Codes = "Sub ShowInfo()\r\n    MsgBox \"Workbook has been re‑signed at \" & Now()\r\nEnd Sub";

                Console.WriteLine($"Added/updated VBA module '{newModuleName}'.");

                // -------------------------------------------------
                // 2. Create a DigitalSignature object from the certificate
                // -------------------------------------------------
                X509Certificate2 certificate = new X509Certificate2(certPath, certPassword);
                DigitalSignature digitalSignature = new DigitalSignature(certificate, signatureComment, DateTime.UtcNow);

                // -------------------------------------------------
                // 3. Sign the VBA project
                // -------------------------------------------------
                vbaProject.Sign(digitalSignature);
                Console.WriteLine("VBA project signed successfully.");

                // -------------------------------------------------
                // 4. Save the workbook
                // -------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsm);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");

                // -------------------------------------------------
                // 5. Verify signature status after reload
                // -------------------------------------------------
                Workbook verifyWb = new Workbook(outputPath);
                VbaProject verifyVba = verifyWb.VbaProject;

                Console.WriteLine("Verification after reload:");
                Console.WriteLine($"  IsSigned      : {verifyVba.IsSigned}");
                Console.WriteLine($"  IsValidSigned : {verifyVba.IsValidSigned}");

                if (verifyVba.IsSigned && verifyVba.IsValidSigned)
                {
                    Console.WriteLine("The VBA project is correctly signed and the signature is valid.");
                }
                else
                {
                    Console.WriteLine("Warning: The VBA project signature is either missing or invalid.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the re‑signing process:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
