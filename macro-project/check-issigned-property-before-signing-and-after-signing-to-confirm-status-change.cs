// Title: Check VBA project IsSigned status before and after signing a macro-enabled workbook with Aspose.Cells for .NET (C#)
// Common Searches: how to check if a VBA project in an XLSM file is signed using Aspose.Cells for .NET | Aspose.Cells C# example to sign a macro-enabled workbook and read IsSigned property | verify VBA digital signature after saving workbook with Aspose.Cells | use X509Certificate2 to sign VBA project in Excel file with Aspose.Cells | reload signed XLSM and confirm IsValidSigned status using Aspose.Cells API
// Tags: Aspose.Cells VBA project signing C# | VbaProject IsSigned check Aspose.Cells | sign macro-enabled XLSM workbook with X509Certificate2 | validate persisted VBA digital signature Aspose.Cells | reload signed workbook verify IsValidSigned Aspose.Cells

using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.DigitalSignatures;

namespace AsposeCellsVbaSignDemo
{
    // The sample loads or creates a macro-enabled XLSM workbook, ensures a VBA project exists, prints the VbaProject.IsSigned and IsValidSigned values, signs the project with an X509Certificate2 when unsigned, saves the workbook, reloads it, and prints the signature status again to confirm the change.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust these to point to real files on your machine
            const string inputWorkbookPath = "input.xlsm";
            const string signedWorkbookPath = "signed_output.xlsm";
            const string certificatePath = "certificate.pfx";
            const string certificatePassword = "password";

            try
            {
                // ------------------------------------------------------------
                // 1. Ensure we have a workbook that contains a VBA project.
                // ------------------------------------------------------------
                Workbook workbook;

                if (File.Exists(inputWorkbookPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputWorkbookPath}\"...");
                    workbook = new Workbook(inputWorkbookPath);
                }
                else
                {
                    Console.WriteLine($"File \"{inputWorkbookPath}\" not found. Creating a new macro-enabled workbook...");

                    // Create an empty workbook and force a macro-enabled format by saving as .xlsm
                    workbook = new Workbook();
                    workbook.Save(inputWorkbookPath, SaveFormat.Xlsm);
                    workbook = new Workbook(inputWorkbookPath);
                }

                // ------------------------------------------------------------
                // 2. Verify that a VBA project exists; if not, create one.
                // ------------------------------------------------------------
                if (workbook.VbaProject == null)
                {
                    Console.WriteLine("VBA project is null – creating a temporary macro-enabled workbook to obtain a VbaProject instance.");
                    // Save as macro-enabled, reload to get a VbaProject object
                    workbook.Save("temp.xlsm", SaveFormat.Xlsm);
                    workbook = new Workbook("temp.xlsm");
                    File.Delete("temp.xlsm");
                }

                VbaProject vbaProject = workbook.VbaProject;

                // ------------------------------------------------------------
                // 3. Check signing status before any operation.
                // ------------------------------------------------------------
                Console.WriteLine($"Before signing: IsSigned = {vbaProject.IsSigned}");
                Console.WriteLine($"Before signing: IsValidSigned = {vbaProject.IsValidSigned}");

                // ------------------------------------------------------------
                // 4. If already signed, we skip signing; otherwise, sign it.
                // ------------------------------------------------------------
                if (!vbaProject.IsSigned)
                {
                    // Ensure the certificate file exists
                    if (!File.Exists(certificatePath))
                    {
                        throw new FileNotFoundException($"Certificate file \"{certificatePath}\" not found.");
                    }

                    // Load the certificate (using .NET X509Certificate2 implementation)
                    X509Certificate2 cert = new X509Certificate2(certificatePath, certificatePassword);
                    DigitalSignature digitalSignature = new DigitalSignature(cert, "Signed by Aspose.Cells demo", DateTime.Now);

                    // Sign the VBA project
                    Console.WriteLine("Signing the VBA project...");
                    vbaProject.Sign(digitalSignature);

                    // Save the signed workbook
                    workbook.Save(signedWorkbookPath, SaveFormat.Xlsm);
                    Console.WriteLine($"Signed workbook saved to \"{signedWorkbookPath}\".");
                }
                else
                {
                    Console.WriteLine("Workbook is already signed – skipping signing step.");
                }

                // ------------------------------------------------------------
                // 5. Reload the workbook to verify persisted signature.
                // ------------------------------------------------------------
                Workbook reloadedWorkbook = new Workbook(signedWorkbookPath);
                VbaProject reloadedVbaProject = reloadedWorkbook.VbaProject;

                Console.WriteLine($"After signing (reloaded): IsSigned = {reloadedVbaProject.IsSigned}");
                Console.WriteLine($"After signing (reloaded): IsValidSigned = {reloadedVbaProject.IsValidSigned}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
