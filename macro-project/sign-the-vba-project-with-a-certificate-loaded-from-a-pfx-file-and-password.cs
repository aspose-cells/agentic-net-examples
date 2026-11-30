// Title: How to sign a VBA project in an XLSM workbook using a PFX certificate with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells sign VBA project with PFX certificate | Programmatically add digital signature to macro-enabled Excel file using Aspose.Cells | Load X509Certificate2 from .pfx and apply to VBA project in Aspose.Cells | Verify VBA project signature after signing with Aspose.Cells in .NET | Create or ensure VBA project exists before signing with Aspose.Cells
// Tags: aspocells vba project digital signature | c# load pfx certificate for vba signing | aspocells sign macro-enabled workbook | verify vba project signature aspocells | add vba module before signing aspocells

using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.DigitalSignatures;

namespace AsposeCellsVbaSigning
{
    // The example loads or creates a macro-enabled XLSM workbook, ensures a VBA project is present, optionally adds a demo VBA module, loads an X509Certificate2 from a PFX file using the supplied password, creates a DigitalSignature object, signs the VBA project, saves the signed workbook, and finally reloads the file to confirm that the VBA project is signed and the signature is valid.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input workbook, certificate file and output workbook.
            // Adjust these paths as needed for your environment.
            string inputWorkbookPath = "input.xlsm";
            string certificatePath = "cert.pfx";
            string certificatePassword = "password";
            string outputWorkbookPath = "SignedVbaProject.xlsm";

            try
            {
                // Verify that the certificate file exists.
                if (!File.Exists(certificatePath))
                {
                    Console.WriteLine($"Certificate file not found: {certificatePath}");
                    return;
                }

                // Load or create the workbook.
                Workbook workbook;
                if (File.Exists(inputWorkbookPath))
                {
                    workbook = new Workbook(inputWorkbookPath);
                    Console.WriteLine($"Loaded workbook: {inputWorkbookPath}");
                }
                else
                {
                    Console.WriteLine("Input workbook not found. Creating a new macro-enabled workbook.");
                    workbook = new Workbook();
                    // Save as macro-enabled to ensure a VBA project container exists.
                    string tempPath = "temp.xlsm";
                    workbook.Save(tempPath, SaveFormat.Xlsm);
                    workbook = new Workbook(tempPath);
                    File.Delete(tempPath);
                }

                // Ensure the workbook has a VBA project.
                if (workbook.VbaProject == null)
                {
                    Console.WriteLine("Workbook does not contain a VBA project. Creating one.");
                    string tempPath = "temp.xlsm";
                    workbook.Save(tempPath, SaveFormat.Xlsm);
                    workbook = new Workbook(tempPath);
                    File.Delete(tempPath);
                }

                VbaProject vbaProject = workbook.VbaProject;

                // Add a simple VBA module if none exist.
                if (vbaProject.Modules.Count == 0)
                {
                    // Use VbaModuleType.Class (Standard is not defined in the current API).
                    int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Class, "DemoModule");
                    VbaModule module = vbaProject.Modules[moduleIndex];
                    module.Codes = "Sub HelloWorld()\r\n    MsgBox \"Hello from signed VBA!\"\r\nEnd Sub";
                    Console.WriteLine("Added a demo VBA module to the project.");
                }

                // Load the certificate from the PFX file.
                X509Certificate2 certificate;
                try
                {
                    certificate = new X509Certificate2(certificatePath, certificatePassword);
                }
                catch (Exception certEx)
                {
                    Console.WriteLine("Failed to load certificate:");
                    Console.WriteLine(certEx.Message);
                    return;
                }

                Console.WriteLine($"Loaded certificate: Subject = {certificate.Subject}");

                // Create a DigitalSignature object using the certificate.
                DigitalSignature digitalSignature = new DigitalSignature(certificate, "Signed by Aspose.Cells example", DateTime.Now);
                Console.WriteLine("DigitalSignature object created.");

                // Sign the VBA project.
                vbaProject.Sign(digitalSignature);
                Console.WriteLine("VBA project signed successfully.");

                // Save the signed workbook.
                workbook.Save(outputWorkbookPath, SaveFormat.Xlsm);
                Console.WriteLine($"Signed workbook saved to: {outputWorkbookPath}");

                // Verify the signature by reloading the file.
                Workbook verifyWorkbook = new Workbook(outputWorkbookPath);
                bool isSigned = verifyWorkbook.VbaProject.IsSigned;
                bool isValidSigned = verifyWorkbook.VbaProject.IsValidSigned;
                Console.WriteLine($"Verification - IsSigned: {isSigned}, IsValidSigned: {isValidSigned}");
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
