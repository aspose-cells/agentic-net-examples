// Title: Create a macro‑enabled Excel workbook, add a VBA class module, and digitally sign the VBA project with a PFX certificate using Aspose.Cells for .NET (C#)
// Common Searches: c# code to add a VBA class module to a new Xlsm workbook with Aspose.Cells | how to apply a digital signature to a VBA project in an Excel file using Aspose.Cells .NET | loading a .pfx certificate in C# and signing a VBA project with Aspose.Cells | verify VBA project signature after saving a macro‑enabled workbook with Aspose.Cells | example of creating and signing a VBA project programmatically in C#
// Tags: Aspose.Cells create macro-enabled workbook C# | Aspose.Cells add VBA class module | Aspose.Cells sign VBA project with X509Certificate2 | Aspose.Cells verify VBA digital signature | Aspose.Cells digital signature for Xlsm files

using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.DigitalSignatures;

namespace AsposeCellsVbaSignDemo
{
    // The sample program creates a new workbook, adds a VBA class module containing a simple macro, loads an X509Certificate2 from a .pfx file, creates a DigitalSignature, signs the VBA project, saves the file as an .xlsm workbook, and then reloads it to confirm that the VBA project is signed and the signature is valid.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the output workbook and the signing certificate.
            // Ensure that the certificate file exists at the specified location.
            string outputPath = "SignedWorkbook.xlsm";
            string certificatePath = "mycert.pfx";
            string certificatePassword = "password";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();

                // ------------------------------------------------------------
                // 2. Access (or create) the VBA project.
                // ------------------------------------------------------------
                VbaProject vbaProject = workbook.VbaProject;
                if (vbaProject == null)
                {
                    // This situation is rare because Aspose.Cells creates an empty VBA project
                    // for a new workbook, but we handle it defensively.
                    workbook.Save(outputPath, SaveFormat.Xlsm);
                    workbook = new Workbook(outputPath);
                    vbaProject = workbook.VbaProject;
                }

                // ------------------------------------------------------------
                // 3. Add a new VBA module and set its code.
                // ------------------------------------------------------------
                int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Class, "MyModule");
                VbaModule vbaModule = vbaProject.Modules[moduleIndex];
                vbaModule.Codes =
                    "Sub HelloWorld()\r\n" +
                    "    MsgBox \"Hello from VBA!\"\r\n" +
                    "End Sub";

                // ------------------------------------------------------------
                // 4. Load the signing certificate.
                // ------------------------------------------------------------
                if (!File.Exists(certificatePath))
                {
                    Console.WriteLine($"Certificate file not found: {certificatePath}");
                    return;
                }

                X509Certificate2 certificate = new X509Certificate2(certificatePath, certificatePassword);
                Console.WriteLine($"Loaded certificate: Subject = {certificate.Subject}");

                // ------------------------------------------------------------
                // 5. Create a DigitalSignature object.
                // ------------------------------------------------------------
                DigitalSignature digitalSignature = new DigitalSignature(
                    certificate,
                    "Signed by Aspose.Cells VBA demo",
                    DateTime.Now);

                // ------------------------------------------------------------
                // 6. Sign the VBA project.
                // ------------------------------------------------------------
                vbaProject.Sign(digitalSignature);
                Console.WriteLine("VBA project signed successfully.");

                // ------------------------------------------------------------
                // 7. Save the workbook as a macro‑enabled file.
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsm);
                Console.WriteLine($"Workbook saved to: {outputPath}");

                // ------------------------------------------------------------
                // 8. Verify the signature by re‑loading the file.
                // ------------------------------------------------------------
                Workbook verifyWorkbook = new Workbook(outputPath);
                VbaProject verifyProject = verifyWorkbook.VbaProject;

                Console.WriteLine($"IsSigned: {verifyProject.IsSigned}");
                Console.WriteLine($"IsValidSigned: {verifyProject.IsValidSigned}");

                if (verifyProject.IsSigned && verifyProject.IsValidSigned)
                {
                    Console.WriteLine("Signature verification succeeded.");
                }
                else
                {
                    Console.WriteLine("Signature verification failed or the project is not signed.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the process:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
