// Title: Sign a VBA project in a macro‑enabled Excel workbook using a PFX certificate with Aspose.Cells for .NET (C#)
// Common Searches: C# example to digitally sign a VBA project in an .xlsm file with a PFX certificate using Aspose.Cells | How to load a .pfx certificate and sign Excel macros programmatically with Aspose.Cells | Aspose.Cells .NET code to verify VBA project signature after signing | Convert a regular workbook to macro‑enabled format before signing VBA with Aspose.Cells | Command‑line tool for signing Excel VBA projects using Aspose.Cells and a password‑protected PFX
// Tags: Aspose.Cells VBA project digital signing | C# PFX certificate loading Aspose.Cells | sign .xlsm workbook macros programmatically | macro-enabled workbook conversion Aspose.Cells | VBA project signature status check Aspose.Cells

using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.DigitalSignatures;

namespace VbaProjectSigner
{
    // The sample loads a macro‑enabled workbook (or converts a regular workbook to .xlsm), reads a password‑protected PFX certificate, creates an Aspose.Cells.DigitalSignature, signs the workbook's VBA project, saves the signed file, and then reloads it to confirm that the VBA project is marked as signed and the signature is valid.
    class Program
    {
        static void Main(string[] args)
        {
            // Expected arguments:
            // 0 - Path to the input workbook (must be macro-enabled, e.g., .xlsm)
            // 1 - Path where the signed workbook will be saved
            // 2 - Path to the PFX certificate file
            // 3 - Password for the PFX certificate
            if (args.Length != 4)
            {
                Console.WriteLine("Usage: VbaProjectSigner <inputWorkbookPath> <outputWorkbookPath> <certificatePfxPath> <certificatePassword>");
                return;
            }

            string inputWorkbookPath = args[0];
            string outputWorkbookPath = args[1];
            string certificatePath = args[2];
            string certificatePassword = args[3];

            // Validate input files
            if (!File.Exists(inputWorkbookPath))
            {
                Console.WriteLine($"Error: Input workbook not found at '{inputWorkbookPath}'.");
                return;
            }

            if (!File.Exists(certificatePath))
            {
                Console.WriteLine($"Error: Certificate file not found at '{certificatePath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputWorkbookPath);

                // Ensure the workbook contains a VBA project.
                // If the workbook was not originally macro-enabled, we need to save it as .xlsm and reload.
                if (workbook.VbaProject == null)
                {
                    Console.WriteLine("The workbook does not contain a VBA project. Converting to macro-enabled format.");
                    string tempPath = Path.Combine(Path.GetDirectoryName(outputWorkbookPath) ?? "", "temp_macro_enabled.xlsm");
                    workbook.Save(tempPath, SaveFormat.Xlsm);
                    workbook = new Workbook(tempPath);
                    File.Delete(tempPath);
                }

                VbaProject vbaProject = workbook.VbaProject;
                if (vbaProject == null)
                {
                    Console.WriteLine("Failed to obtain VBA project after conversion.");
                    return;
                }

                // Load the certificate from the PFX file
                X509Certificate2 certificate = new X509Certificate2(certificatePath, certificatePassword, X509KeyStorageFlags.MachineKeySet);
                if (!certificate.HasPrivateKey)
                {
                    Console.WriteLine("The provided certificate does not contain a private key required for signing.");
                    return;
                }

                // Create a DigitalSignature instance
                DigitalSignature digitalSignature = new DigitalSignature(certificate, "Signed by VbaProjectSigner", DateTime.UtcNow);

                // Sign the VBA project
                vbaProject.Sign(digitalSignature);
                Console.WriteLine("VBA project signed successfully.");

                // Save the signed workbook
                workbook.Save(outputWorkbookPath, SaveFormat.Xlsm);
                Console.WriteLine($"Signed workbook saved to '{outputWorkbookPath}'.");

                // Verify the signature by reloading the file
                Workbook verificationWorkbook = new Workbook(outputWorkbookPath);
                VbaProject verificationProject = verificationWorkbook.VbaProject;

                if (verificationProject != null && verificationProject.IsSigned)
                {
                    Console.WriteLine("Verification: VBA project is marked as signed.");
                    Console.WriteLine($"Verification: Signature validity = {verificationProject.IsValidSigned}");
                }
                else
                {
                    Console.WriteLine("Verification: VBA project is not recognized as signed.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the signing process:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
