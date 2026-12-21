// Title: Remove digital signature from a VBA project in an .xlsm workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# code to unsign a VBA project in an .xlsm file using Aspose.Cells | how to clear a VBA macro digital signature with Aspose.Cells .NET | verify VbaProject.IsSigned after removing signature in C# | copy VBA modules to a new workbook to remove signature Aspose.Cells | Aspose.Cells remove certificate from signed VBA macro workbook | create unsigned copy of signed VBA project programmatically in .NET
// Tags: remove VBA project signature using Aspose.Cells | duplicate VBA modules without certificate C# | unsign .xlsm workbook programmatically | validate VbaProject.IsSigned after removal | generate unsigned VBA macro workbook Aspose

using System;
using System.IO;
using System.Text;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.DigitalSignatures;

namespace RemoveVbaSignatureDemo
{
    // The example loads an .xlsm workbook that contains a signed VBA project (or creates and signs one), then creates a new workbook, copies only the VBA modules while omitting the digital signature, saves the unsigned copy, and finally reloads it to confirm that VbaProject.IsSigned is false and the macro code remains intact.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust these to point to real files on your machine
            string signedWorkbookPath = "SignedVbaProject.xlsm";   // workbook that already contains a signed VBA project
            string certificatePath = "certificate.pfx";          // certificate used for signing (optional)
            string certificatePassword = "password";             // password for the certificate
            string unsignedCopyPath = "UnsignedVbaCopy.xlsm";

            try
            {
                // -----------------------------------------------------------------
                // 1. Load a workbook that already has a VBA project.
                //    If the file does not exist we create one, add a module and
                //    sign it (if a certificate file is available). This ensures
                //    we have a signed VBA project to start with.
                // -----------------------------------------------------------------
                Workbook sourceWorkbook;
                if (File.Exists(signedWorkbookPath))
                {
                    sourceWorkbook = new Workbook(signedWorkbookPath);
                    Console.WriteLine($"Loaded existing workbook: {signedWorkbookPath}");
                }
                else
                {
                    // Create a new workbook and add a simple VBA module
                    sourceWorkbook = new Workbook();
                    VbaProject srcVba = sourceWorkbook.VbaProject;
                    srcVba.Name = "DemoVbaProject";
                    srcVba.Encoding = Encoding.UTF8;

                    int modIdx = srcVba.Modules.Add(VbaModuleType.Procedural, "DemoModule");
                    VbaModule demoModule = srcVba.Modules[modIdx];
                    demoModule.Codes = "Sub HelloWorld()\r\n    MsgBox \"Hello from VBA!\"\r\nEnd Sub";

                    // If a certificate file is present, sign the VBA project
                    if (File.Exists(certificatePath))
                    {
                        try
                        {
                            X509Certificate2 cert = new X509Certificate2(certificatePath, certificatePassword);
                            DigitalSignature signature = new DigitalSignature(cert, "Demo signing", DateTime.UtcNow);
                            srcVba.Sign(signature);
                            Console.WriteLine("VBA project signed with provided certificate.");
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Failed to sign VBA project: {ex.Message}");
                        }
                    }
                    else
                    {
                        Console.WriteLine("Certificate file not found – workbook will remain unsigned.");
                    }

                    // Save the workbook so we have a file to work with later
                    sourceWorkbook.Save(signedWorkbookPath, SaveFormat.Xlsm);
                    Console.WriteLine($"Created and saved workbook: {signedWorkbookPath}");
                }

                // -----------------------------------------------------------------
                // 2. Verify the signature status of the loaded workbook.
                // -----------------------------------------------------------------
                Console.WriteLine($"IsSigned before removal: {sourceWorkbook.VbaProject.IsSigned}");
                Console.WriteLine($"IsValidSigned before removal: {sourceWorkbook.VbaProject.IsValidSigned}");

                // -----------------------------------------------------------------
                // 3. Remove the digital signature.
                //    Workaround: copy VBA modules to a new workbook without copying the signature.
                // -----------------------------------------------------------------
                Workbook unsignedWorkbook = new Workbook();
                VbaProject destVba = unsignedWorkbook.VbaProject;

                // Preserve basic project properties (name, encoding) – these do not carry signature information.
                destVba.Name = sourceWorkbook.VbaProject.Name;
                destVba.Encoding = sourceWorkbook.VbaProject.Encoding;

                // Copy each module from the source project (only source code is needed)
                foreach (VbaModule srcModule in sourceWorkbook.VbaProject.Modules)
                {
                    int newIdx = destVba.Modules.Add(srcModule.Type, srcModule.Name);
                    VbaModule destModule = destVba.Modules[newIdx];
                    destModule.Codes = srcModule.Codes;
                }

                // Save the unsigned copy
                unsignedWorkbook.Save(unsignedCopyPath, SaveFormat.Xlsm);
                Console.WriteLine($"Unsigned copy saved to: {unsignedCopyPath}");

                // -----------------------------------------------------------------
                // 4. Load the unsigned copy and verify that IsSigned is now false.
                // -----------------------------------------------------------------
                if (File.Exists(unsignedCopyPath))
                {
                    Workbook verifyWorkbook = new Workbook(unsignedCopyPath);
                    Console.WriteLine($"IsSigned after removal: {verifyWorkbook.VbaProject.IsSigned}");
                    Console.WriteLine($"IsValidSigned after removal: {verifyWorkbook.VbaProject.IsValidSigned}");

                    // -----------------------------------------------------------------
                    // 5. Optional: display module count to prove VBA code survived.
                    // -----------------------------------------------------------------
                    Console.WriteLine($"Module count in unsigned workbook: {verifyWorkbook.VbaProject.Modules.Count}");
                    foreach (VbaModule mod in verifyWorkbook.VbaProject.Modules)
                    {
                        Console.WriteLine($" - Module: {mod.Name}, Type: {mod.Type}");
                    }
                }
                else
                {
                    Console.WriteLine("Unsigned copy file not found – cannot verify removal.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }

            Console.WriteLine("Process completed. Press any key to exit.");
            Console.ReadKey();
        }
    }
}
