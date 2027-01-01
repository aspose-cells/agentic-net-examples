// Title: Check VBA project IsSigned status before and after signing a macro-enabled Excel file with Aspose.Cells for .NET (C#)
// Common Searches: how to determine if a VBA project in an .xlsm workbook is signed using Aspose.Cells C# | C# code to sign a macro-enabled Excel file with a certificate and verify IsSigned property with Aspose.Cells | verify digital signature persistence after saving a signed VBA project using Aspose.Cells for .NET | Aspose.Cells example to load, sign, save, and reload a VBA project and check IsValidSigned | checking VBA project signature status before signing with Aspose.Cells in C#
// Tags: Aspose.Cells VBA project signing C# | digital signature validation for XLSM workbook Aspose.Cells | sign macro-enabled Excel file with X509Certificate2 Aspose.Cells | reload signed VBA project to confirm IsSigned Aspose.Cells | check IsValidSigned after saving workbook Aspose.Cells

using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.DigitalSignatures;

namespace AsposeCellsVbaSigningDemo
{
    // The sample loads an .xlsm workbook, prints the VBA project's IsSigned and IsValidSigned flags, signs the project with an X509Certificate2‑based DigitalSignature when unsigned, saves the workbook, reloads it, and prints the signature flags again to confirm that the signing status changed and persisted.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            string inputPath = "UnsignedVba.xlsm";          // workbook that contains a VBA project but is not signed
            string signedOutputPath = "SignedVba.xlsm";    // where the signed workbook will be saved
            string certificatePath = "cert.pfx";           // PKCS#12 certificate file
            string certificatePassword = "password";       // password for the certificate

            // Verify that required files exist
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input workbook \"{inputPath}\" not found.");
                return;
            }
            if (!File.Exists(certificatePath))
            {
                Console.WriteLine($"Error: Certificate file \"{certificatePath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook that contains a VBA project
                Workbook workbook = new Workbook(inputPath);

                // Ensure the workbook actually has a VBA project
                if (workbook.VbaProject == null)
                {
                    Console.WriteLine("The workbook does not contain a VBA project. Exiting.");
                    return;
                }

                // Check signing status before signing
                Console.WriteLine($"Before signing – IsSigned: {workbook.VbaProject.IsSigned}");
                Console.WriteLine($"Before signing – IsValidSigned: {workbook.VbaProject.IsValidSigned}");

                // If already signed, just report and exit
                if (workbook.VbaProject.IsSigned)
                {
                    Console.WriteLine("The VBA project is already signed. No further action required.");
                }
                else
                {
                    // Load the signing certificate
                    X509Certificate2 cert = new X509Certificate2(certificatePath, certificatePassword);
                    // Create a DigitalSignature instance (using the .NET constructor)
                    DigitalSignature signature = new DigitalSignature(cert, "Signed by Aspose.Cells demo", DateTime.Now);

                    // Sign the VBA project
                    workbook.VbaProject.Sign(signature);
                    Console.WriteLine("VBA project has been signed.");

                    // Save the signed workbook
                    workbook.Save(signedOutputPath, SaveFormat.Xlsm);
                    Console.WriteLine($"Signed workbook saved to \"{signedOutputPath}\".");

                    // Reload the saved workbook to verify persistence of the signature
                    Workbook reloaded = new Workbook(signedOutputPath);
                    Console.WriteLine($"After reload – IsSigned: {reloaded.VbaProject.IsSigned}");
                    Console.WriteLine($"After reload – IsValidSigned: {reloaded.VbaProject.IsValidSigned}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
