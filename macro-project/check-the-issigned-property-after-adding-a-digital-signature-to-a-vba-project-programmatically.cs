// Title: How to verify VBA project IsSigned and IsValidSigned after adding a digital signature with Aspose.Cells in C#
// Common Searches: C# Aspose.Cells check VbaProject.IsSigned after signing a macro workbook | verify VBA project digital signature validity using Aspose.Cells API | programmatically sign .xlsm VBA project with X509Certificate2 and read IsValidSigned in C# | Aspose.Cells example for loading a signed workbook and determining VBA signature status | use DigitalSignature class to sign a VBA project and confirm signature properties
// Tags: Aspose.Cells VBA digital signature API | C# check VbaProject signature status | sign .xlsm macro workbook with X509Certificate2 | validate VBA project signature using Aspose.Cells | DigitalSignature class for VBA project signing

using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.DigitalSignatures;

namespace VbaSignatureCheck
{
    // The sample loads an X509Certificate2 from a PFX file, creates a temporary .xlsm workbook, adds a VBA module, signs the VbaProject with a DigitalSignature, saves the workbook, then reloads it to output the VbaProject.IsSigned and VbaProject.IsValidSigned properties.
    class Program
    {
        static void Main(string[] args)
        {
            // Expected arguments:
            // 0 - Path to a PFX certificate file used for signing
            // 1 - Password for the PFX certificate
            // 2 - (Optional) Output path for the signed workbook
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: VbaSignatureCheck <certificatePath> <certificatePassword> [outputPath]");
                return;
            }

            string certPath = args[0];
            string certPassword = args[1];
            string outputPath = args.Length >= 3
                ? args[2]
                : Path.Combine(Environment.CurrentDirectory, "SignedWorkbook.xlsm");

            if (!File.Exists(certPath))
            {
                Console.WriteLine($"Error: Certificate file not found at '{certPath}'.");
                return;
            }

            try
            {
                // Load the certificate
                X509Certificate2 certificate = new X509Certificate2(certPath, certPassword);
                Console.WriteLine("Certificate loaded successfully.");

                // -----------------------------------------------------------------
                // Step 1: Create a new workbook and force creation of a VBA project
                // -----------------------------------------------------------------
                string tempMacroPath = Path.Combine(Path.GetTempPath(), $"temp_{Guid.NewGuid()}.xlsm");
                using (Workbook wb = new Workbook())
                {
                    wb.Save(tempMacroPath, SaveFormat.Xlsm);
                }

                // Reload the workbook so that VbaProject is available
                using (Workbook workbook = new Workbook(tempMacroPath))
                {
                    // Clean up temporary file
                    try { File.Delete(tempMacroPath); } catch { /* ignore */ }

                    // -----------------------------------------------------------------
                    // Step 2: Add a VBA module with simple code
                    // -----------------------------------------------------------------
                    VbaProject vbaProject = workbook.VbaProject;
                    if (vbaProject == null)
                    {
                        Console.WriteLine("Error: Unable to obtain VbaProject from the workbook.");
                        return;
                    }

                    // Use VbaModuleType.Class (standard module) – the enum does not contain 'Standard' in this version
                    int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Class, "DemoModule");
                    VbaModule module = vbaProject.Modules[moduleIndex];
                    module.Codes = "Sub HelloWorld()\r\n    MsgBox \"Hello from Aspose.Cells!\"\r\nEnd Sub";

                    Console.WriteLine("VBA module added.");

                    // -----------------------------------------------------------------
                    // Step 3: Sign the VBA project using the loaded certificate
                    // -----------------------------------------------------------------
                    DigitalSignature vbaSignature = new DigitalSignature(certificate, "Signed by Aspose.Cells demo", DateTime.Now);
                    vbaProject.Sign(vbaSignature);
                    Console.WriteLine("VBA project signed.");

                    // -----------------------------------------------------------------
                    // Step 4: Save the signed workbook
                    // -----------------------------------------------------------------
                    string outputDir = Path.GetDirectoryName(outputPath);
                    if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                    {
                        Directory.CreateDirectory(outputDir);
                    }

                    workbook.Save(outputPath, SaveFormat.Xlsm);
                    Console.WriteLine($"Signed workbook saved to: {outputPath}");

                    // -----------------------------------------------------------------
                    // Step 5: Reload and verify IsSigned / IsValidSigned properties
                    // -----------------------------------------------------------------
                    using (Workbook reloaded = new Workbook(outputPath))
                    {
                        VbaProject reloadedVba = reloaded.VbaProject;
                        if (reloadedVba == null)
                        {
                            Console.WriteLine("Error: Reloaded workbook does not contain a VBA project.");
                        }
                        else
                        {
                            Console.WriteLine($"IsSigned after signing: {reloadedVba.IsSigned}");
                            Console.WriteLine($"IsValidSigned after signing: {reloadedVba.IsValidSigned}");
                        }
                    }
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
