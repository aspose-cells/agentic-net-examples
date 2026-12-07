// Title: How to sign a VBA project in an .xlsm workbook with a password‑protected PFX certificate using Aspose.Cells for .NET
// Common Searches: C# example for signing an Excel .xlsm VBA project with a PFX certificate using Aspose.Cells | load X509Certificate2 from a password protected .pfx file for Excel macro signing in .NET | Aspose.Cells digital signature of VBA project and verify signature in C# | command line tool to sign macro‑enabled workbook with certificate using Aspose.Cells | how to check IsSigned and IsValidSigned properties of VBA project after signing with Aspose.Cells
// Tags: Aspose.Cells VBA project digital signature C# | sign .xlsm workbook with X509Certificate2 PFX | Excel macro signing using Aspose.Cells API | verify VBA project signature properties Aspose.Cells | load certificate from PFX for Excel automation .NET

using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.DigitalSignatures;
using Aspose.Cells.Vba;

namespace AsposeCellsVbaSigning
{
    // The sample loads a macro‑enabled .xlsm workbook, creates an X509Certificate2 from a password‑protected PFX file, builds a DigitalSignature, signs the workbook’s VbaProject with Aspose.Cells, saves the signed file, and then reloads it to confirm the IsSigned and IsValidSigned status.
    class Program
    {
        static void Main(string[] args)
        {
            // Expected arguments:
            // 0 - Path to the macro-enabled workbook (.xlsm) to be signed
            // 1 - Path to the PFX certificate file
            // 2 - Password for the PFX file
            // 3 - (Optional) Path for the signed output workbook
            if (args.Length < 3)
            {
                Console.WriteLine("Usage: AsposeCellsVbaSigning <input.xlsm> <certificate.pfx> <pfxPassword> [output.xlsm]");
                return;
            }

            string inputWorkbookPath = args[0];
            string pfxPath = args[1];
            string pfxPassword = args[2];
            string outputWorkbookPath = args.Length >= 4 ? args[3] : Path.Combine(
                Path.GetDirectoryName(inputWorkbookPath) ?? Environment.CurrentDirectory,
                Path.GetFileNameWithoutExtension(inputWorkbookPath) + "_Signed.xlsm");

            if (!File.Exists(inputWorkbookPath))
            {
                Console.WriteLine($"Error: Input workbook not found at '{inputWorkbookPath}'.");
                return;
            }

            if (!File.Exists(pfxPath))
            {
                Console.WriteLine($"Error: Certificate file not found at '{pfxPath}'.");
                return;
            }

            try
            {
                // Load the workbook (must be a macro-enabled file to have a VBA project)
                using (Workbook workbook = new Workbook(inputWorkbookPath))
                {
                    // Ensure the workbook actually contains a VBA project
                    VbaProject vbaProject = workbook.VbaProject;
                    if (vbaProject == null)
                    {
                        Console.WriteLine("Error: The workbook does not contain a VBA project.");
                        return;
                    }

                    // Load the certificate from the PFX file
                    X509Certificate2 certificate = new X509Certificate2(
                        pfxPath,
                        pfxPassword,
                        X509KeyStorageFlags.MachineKeySet | X509KeyStorageFlags.PersistKeySet);

                    // Create a digital signature object using the certificate
                    DigitalSignature digitalSignature = new DigitalSignature(
                        certificate,
                        "Signed by Aspose.Cells VBA signing utility",
                        DateTime.UtcNow);

                    // Sign the VBA project
                    vbaProject.Sign(digitalSignature);
                    Console.WriteLine("VBA project signed successfully.");

                    // Save the signed workbook
                    workbook.Save(outputWorkbookPath, SaveFormat.Xlsm);
                    Console.WriteLine($"Signed workbook saved to: {outputWorkbookPath}");
                }

                // Verify the signature by reloading the saved file
                using (Workbook verifyWorkbook = new Workbook(outputWorkbookPath))
                {
                    VbaProject verifyVba = verifyWorkbook.VbaProject;
                    if (verifyVba != null)
                    {
                        Console.WriteLine($"IsSigned: {verifyVba.IsSigned}");
                        Console.WriteLine($"IsValidSigned: {verifyVba.IsValidSigned}");
                    }
                    else
                    {
                        Console.WriteLine("Verification failed: No VBA project found in the saved workbook.");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred during the signing process:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
