// Title: Digitally sign a VBA project in an XLSM workbook with a password‑protected PFX certificate using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells sign VBA project in macro‑enabled workbook using PFX certificate | How to apply a digital signature to an Excel VBA project with a protected .pfx file in .NET | Verify VBA project signature after signing with Aspose.Cells in C# | Load X509Certificate2 from password protected PFX and sign XLSM macro using Aspose.Cells | Programmatically create and sign a VBA module in an XLSM file with Aspose.Cells
// Tags: Aspose.Cells VBA project digital signature | sign XLSM workbook with PFX certificate | C# load X509Certificate2 from password protected .pfx | verify VBA project signature Aspose.Cells | create demo VBA module Aspose.Cells

using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.DigitalSignatures;

namespace AsposeCellsVbaSigning
{
    // This C# example loads a macro‑enabled XLSM workbook (creating a simple VBA module if missing), reads a password‑protected PFX certificate into an X509Certificate2 object, builds an Aspose.Cells DigitalSignature, signs the workbook's VbaProject, saves the signed file, and then reloads it to confirm that the VBA project is signed and the signature is valid.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // Expected arguments (in order):
            //   1. Path to the macro-enabled workbook (XLSM) to be signed.
            //   2. Path to the PFX certificate file.
            //   3. Password for the PFX certificate.
            //   4. Path where the signed workbook will be saved.
            // -----------------------------------------------------------------
            // If arguments are missing, the program will use demo files located
            // in the same folder as the executable.
            string workbookPath = args.Length > 0 ? args[0] : "DemoWorkbook.xlsm";
            string pfxPath = args.Length > 1 ? args[1] : "DemoCertificate.pfx";
            string pfxPassword = args.Length > 2 ? args[2] : "StrongPassword123!";
            string outputPath = args.Length > 3 ? args[3] : "SignedDemoWorkbook.xlsm";

            try
            {
                // Ensure the workbook exists; if not, create a minimal macro-enabled workbook.
                if (!File.Exists(workbookPath))
                {
                    Console.WriteLine($"Workbook not found at '{workbookPath}'. Creating a demo workbook with a VBA module.");
                    CreateDemoWorkbook(workbookPath);
                }

                // Ensure the certificate file exists.
                if (!File.Exists(pfxPath))
                {
                    Console.WriteLine($"ERROR: Certificate file not found at '{pfxPath}'.");
                    return;
                }

                // Load the workbook.
                Console.WriteLine($"Loading workbook '{workbookPath}'...");
                Workbook workbook = new Workbook(workbookPath);

                // Access the VBA project.
                VbaProject vbaProject = workbook.VbaProject;
                if (vbaProject == null)
                {
                    Console.WriteLine("ERROR: The workbook does not contain a VBA project.");
                    return;
                }

                // Load the certificate from the PFX file.
                Console.WriteLine($"Loading certificate from '{pfxPath}'...");
                X509Certificate2 certificate;
                try
                {
                    certificate = new X509Certificate2(pfxPath, pfxPassword, X509KeyStorageFlags.MachineKeySet);
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Failed to load certificate:");
                    Console.WriteLine(ex.Message);
                    return;
                }

                // Create a DigitalSignature instance.
                DigitalSignature digitalSignature = new DigitalSignature(
                    certificate,
                    "Signed by Aspose.Cells VBA signing demo",
                    DateTime.UtcNow);

                // Sign the VBA project.
                Console.WriteLine("Signing the VBA project...");
                vbaProject.Sign(digitalSignature);

                // Save the signed workbook.
                Console.WriteLine($"Saving signed workbook to '{outputPath}'...");
                workbook.Save(outputPath, SaveFormat.Xlsm);

                // Verify the signature by reloading the file.
                Console.WriteLine("Verifying the signature...");
                Workbook verificationWorkbook = new Workbook(outputPath);
                bool isSigned = verificationWorkbook.VbaProject.IsSigned;
                bool isValid = verificationWorkbook.VbaProject.IsValidSigned;

                Console.WriteLine($"VBA Project IsSigned: {isSigned}");
                Console.WriteLine($"VBA Project IsValidSigned: {isValid}");

                Console.WriteLine("Operation completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="path">Full path where the workbook will be saved.</param>
        private static void CreateDemoWorkbook(string path)
        {
            try
            {
                // Create a new workbook.
                Workbook wb = new Workbook();

                // Add a simple VBA module.
                VbaProject vbaProject = wb.VbaProject;
                // Use Class type as a generic module (Standard type not available in this version).
                int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Class, "DemoModule");
                VbaModule module = vbaProject.Modules[moduleIndex];
                module.Codes = @"
Sub DemoMacro()
    MsgBox ""Hello from the demo VBA macro!""
End Sub";

                // Save as macro-enabled workbook.
                wb.Save(path, SaveFormat.Xlsm);
                Console.WriteLine($"Demo workbook created at '{path}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to create demo workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
