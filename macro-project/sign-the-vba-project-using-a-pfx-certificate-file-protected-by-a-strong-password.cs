// Title: Digitally sign a VBA project in a macro‑enabled Excel (.xlsm) workbook using a password‑protected PFX certificate with Aspose.Cells for .NET (C#)
// Common Searches: C# example for signing a VBA project in an .xlsm file with a PFX certificate using Aspose.Cells | How to apply a digital signature to a macro‑enabled Excel workbook in .NET | Aspose.Cells code to load a password protected .pfx file and sign VBA macros | Verify VBA project signature after signing with Aspose.Cells C# | Sign Excel macro project using X509Certificate2 and Aspose.Cells
// Tags: Aspose.Cells VBA project digital signing | C# load PFX certificate for Excel macro signing | macro-enabled workbook signature verification | X509Certificate2 integration for Excel VBA signing | save signed .xlsm workbook using Aspose.Cells

using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.DigitalSignatures;

namespace SignVbaProject
{
    // The sample loads a macro‑enabled .xlsm workbook, ensures it contains a VBA project, reads a password‑protected PFX certificate into an X509Certificate2 object, creates an Aspose.Cells DigitalSignature, signs the VBA project, saves the workbook, and then reloads it to confirm that the VBA project is signed and the signature is valid.
    class Program
    {
        static void Main(string[] args)
        {
            // Expected arguments:
            // 1. Path to the input Excel file (must be macro-enabled .xlsm)
            // 2. Path to the output signed Excel file
            // 3. Path to the PFX certificate file
            // 4. Password for the PFX certificate
            if (args.Length != 4)
            {
                Console.WriteLine("Usage: SignVbaProject <input.xlsm> <output.xlsm> <certificate.pfx> <pfxPassword>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];
            string certPath = args[2];
            string certPassword = args[3];

            // Validate input file
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file not found: {inputPath}");
                return;
            }

            // Validate certificate file
            if (!File.Exists(certPath))
            {
                Console.WriteLine($"Error: Certificate file not found: {certPath}");
                return;
            }

            try
            {
                // Load the workbook (must be macro-enabled)
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook: {inputPath}");

                // Ensure the workbook actually contains a VBA project
                VbaProject vbaProject = workbook.VbaProject;
                if (vbaProject == null)
                {
                    Console.WriteLine("Error: The workbook does not contain a VBA project.");
                    return;
                }

                // Load the certificate from the PFX file
                X509Certificate2 certificate = new X509Certificate2(certPath, certPassword, X509KeyStorageFlags.MachineKeySet);
                Console.WriteLine($"Loaded certificate: {certificate.Subject}");

                // Create a DigitalSignature instance
                DigitalSignature digitalSignature = new DigitalSignature(certificate, "Signed by Aspose.Cells example", DateTime.UtcNow);
                Console.WriteLine("DigitalSignature object created.");

                // Sign the VBA project
                vbaProject.Sign(digitalSignature);
                Console.WriteLine("VBA project signed successfully.");

                // Save the signed workbook
                workbook.Save(outputPath, SaveFormat.Xlsm);
                Console.WriteLine($"Signed workbook saved to: {outputPath}");

                // Verify the signature by reloading the file
                Workbook verifyWorkbook = new Workbook(outputPath);
                bool isSigned = verifyWorkbook.VbaProject.IsSigned;
                bool isValid = verifyWorkbook.VbaProject.IsValidSigned;
                Console.WriteLine($"Verification - IsSigned: {isSigned}, IsValidSigned: {isValid}");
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
